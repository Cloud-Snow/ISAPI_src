using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Portal.UserProfiles;

internal static class MySiteDocumentParserHelpers
{
	[Flags]
	private enum ParserTurnOffSkipReasons
	{
		None = 0,
		NotMySiteLibrary = 1,
		HasWorkFlow = 2,
		HasCustomFields = 4
	}

	private static readonly HashSet<Guid> DefaultParserFields = new HashSet<Guid>(new Guid[5]
	{
		MySiteConstants.Name_FieldID,
		MySiteConstants.Title_FieldID,
		MySiteConstants.IsMyDocuments_FieldID,
		MySiteConstants.SharedWithInternal_FieldID,
		MySiteConstants.ContentType_FieldID
	});

	internal static void TurnOnDocumentParserForSPWeb(SPWeb web)
	{
		if (web != null && !web.ParserEnabled)
		{
			web.ParserEnabled = true;
			web.Update();
		}
	}

	internal static void SetNewValueForDocumentsLibraryParserDisabledFlag(SPWeb web, bool value)
	{
		SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(web);
		if (mySiteDocumentLibrary != null && mySiteDocumentLibrary.ParserDisabled != value)
		{
			mySiteDocumentLibrary.ParserDisabled = value;
			mySiteDocumentLibrary.Update();
		}
	}

	internal static void MySite_DocumentTurnOffParserEnabledUpgrade(SPLog Log, SPSite site)
	{
		Log.InfoTag(7460643u, "Begin MySite_DocumentTurnOffParserEnabledUpgrade() [SPSite Url=" + site.Url + "]");
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.DocumentTurnOffParserEnabledUpgrade))
		{
			Log.InfoTag(7460672u, "MySite_DocumentTurnOffParserEnabledUpgrade(): flight DocumentTurnOffParserEnabledUpgrade is off, skip turnning off doclib parser");
			return;
		}
		SPWeb rootWeb = site.RootWeb;
		if (rootWeb != null)
		{
			if (rootWeb.WebTemplateId == MySiteConstants.MySitePersonalWebTemplateId)
			{
				Log.InfoTag(6064009u, "MySite_DocumentTurnOffParserEnabledUpgrade(): turning off doclib parser for [SPWeb Url=" + rootWeb.Url + "]");
				try
				{
					DocumentTurnOffParserEnabledUpgrade(Log, rootWeb);
				}
				catch (SPException ex)
				{
					Log.WarningTag(6064010u, "Failed to upgrade. Exception: {0}. Trying to upgrade with newly opened web", ex.ToString());
					using SPWeb web = rootWeb.Site.OpenWeb();
					DocumentTurnOffParserEnabledUpgrade(Log, web);
				}
				Log.InfoTag(6064011u, "MySite_DocumentTurnOffParserEnabledUpgrade(): finished turnning off doclib parser for [SPWeb Url=" + rootWeb.Url + "]");
			}
		}
		else
		{
			Log.InfoTag(7460673u, "MySite_DocumentTurnOffParserEnabledUpgrade(): RootWeb is null!");
		}
		Log.InfoTag(7460674u, "End MySite_DocumentTurnOffParserEnabledUpgrade() [SPSite Url=" + site.Url + "]");
	}

	internal static void DocumentTurnOffParserEnabledUpgrade(SPLog log, SPWeb web)
	{
		TurnOnDocumentParserForSPWeb(web);
		TurnOffMySiteDocumentListParser(log, web);
	}

	private static void TurnOffMySiteDocumentListParser(SPLog log, SPWeb web)
	{
		SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(web);
		if (mySiteDocumentLibrary != null && !mySiteDocumentLibrary.ParserDisabled && ShouldMySiteDocumentListParserBeTurnedOff(log, mySiteDocumentLibrary))
		{
			mySiteDocumentLibrary.ParserDisabled = true;
			mySiteDocumentLibrary.Update();
		}
	}

	private static bool ShouldMySiteDocumentListParserBeTurnedOff(SPLog log, SPList list)
	{
		ParserTurnOffSkipReasons parserTurnOffSkipReasons = ParserTurnOffSkipReasons.None;
		if (list.BaseTemplate != SPListTemplateType.MySiteDocumentLibrary)
		{
			parserTurnOffSkipReasons = ParserTurnOffSkipReasons.NotMySiteLibrary;
		}
		else
		{
			if (list.WorkflowAssociations.Count > 0)
			{
				parserTurnOffSkipReasons |= ParserTurnOffSkipReasons.HasWorkFlow;
			}
			bool flag = false;
			foreach (SPField field in list.Fields)
			{
				if (!field.Hidden && !field.ReadOnlyField && !DefaultParserFields.Contains(field.Id))
				{
					flag = true;
					break;
				}
			}
			if (flag)
			{
				parserTurnOffSkipReasons |= ParserTurnOffSkipReasons.HasCustomFields;
			}
		}
		string text = string.Concat("SPList [ID = ", list.ID, ", Title = ", list.Title, " ]");
		bool flag2 = parserTurnOffSkipReasons.Equals(ParserTurnOffSkipReasons.None);
		if (flag2)
		{
			log.InfoTag(6625417u, "Document parser SHOULD be turned off for " + text);
		}
		else
		{
			log.InfoTag(6625418u, "Document parser SHOULD NOT be turned off for " + text + ". Reason: " + parserTurnOffSkipReasons);
		}
		return flag2;
	}
}
