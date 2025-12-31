using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class MySitePersonalSiteFeatureReceiver : SPFeatureReceiver
{
	private SPLog m_log;

	private SPLog Log
	{
		get
		{
			if (m_log == null)
			{
				m_log = SPLog.GetInstance(GetType());
			}
			return m_log;
		}
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		Log.InfoTag(2454997u, "Activating MySitePersonalSite Feature");
		if (!(properties.Feature.Parent is SPSite sPSite))
		{
			throw new InvalidOperationException("Feature has no parent.");
		}
		SPFeatureActivationPhase effectiveFeatureActivationPhase = SPFeatureActivationContext.Current.GetEffectiveFeatureActivationPhase(properties.Feature.DefinitionId);
		_ = 1;
		if (effectiveFeatureActivationPhase != SPFeatureActivationPhase.CopyingSiteFromSiteMaster)
		{
			SPWeb rootWeb = sPSite.RootWeb;
			rootWeb.AllProperties["SRCH_TRAGET_RESULTS_PAGE"] = UrlUtility.EnsureTrailingSlash(SPUtility.GetLayoutsFolder(sPSite)) + "OSSSearchResults.aspx";
			rootWeb.Update();
		}
		Log.InfoTag(7222883u, "MySitePersonalSiteFeatureReceiver.FeatureActivated: turnning off parser for OneDrive doclib");
		MySiteDocumentParserHelpers.MySite_DocumentTurnOffParserEnabledUpgrade(Log, sPSite);
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		Log.InfoTag(2454998u, "Deactivating MySitePersonalSite Feature");
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
	}
}
