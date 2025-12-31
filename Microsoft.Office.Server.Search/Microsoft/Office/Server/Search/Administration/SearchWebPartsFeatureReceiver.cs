using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class SearchWebPartsFeatureReceiver : SPFeatureReceiver
{
	private static readonly string[] OldWebparts = new string[17]
	{
		"VisualBestBet.dwp", "AdvancedSearchBox.dwp", "SearchBox.dwp", "SearchCoreResults.webpart", "searchsummary.dwp", "searchstats.dwp", "searchpaging.dwp", "SearchBestBets.webpart", "SearchActionLinks.webpart", "TopAnswer.webpart",
		"SummaryResults.webpart", "Refinement.webpart", "DualChineseSearch.dwp", "QuerySuggestions.webpart", "PeopleSearchCoreResults.webpart", "PeopleRefinement.webpart", "PeopleSearchBox.dwp"
	};

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1372697u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Activating search WebParts feature...");
		try
		{
			RemoveWebparts(properties);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1372698u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Activation failed: {0}", ex);
		}
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		ULS.SendTraceTag(1372699u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Upgrading search WebParts feature...");
		if (string.Equals(upgradeActionName, "RemoveOldWebparts", StringComparison.Ordinal))
		{
			try
			{
				RemoveWebparts(properties);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1372700u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Upgrade failed: {0}", ex);
			}
		}
		if (string.Equals(upgradeActionName, "RemoveFiles", StringComparison.Ordinal))
		{
			try
			{
				RemoveFiles(properties, parameters["FileNames"]);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1372701u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Upgrade failed in RemoveFiles: {0}", ex2);
			}
		}
		if (string.Equals(upgradeActionName, "SyncTemplates", StringComparison.Ordinal))
		{
			try
			{
				Microsoft.Office.Server.Search.Administration.SearchTemplatesUtility.ReprovisionDisplayTemplateFilesForFeature(properties, parameters, removeOnlyIfGhosted: true);
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(1951888u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Upgrade failed in {0}: {1}", "SyncTemplates", ex3);
			}
		}
	}

	private static void RemoveWebparts(SPFeatureReceiverProperties properties)
	{
		RemoveWebparts(properties, OldWebparts);
	}

	internal static void RemoveWebparts(SPFeatureReceiverProperties properties, string[] webpartsToDelete)
	{
		ULS.SendTraceTag(1372702u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Removing old webparts...");
		if (properties == null)
		{
			return;
		}
		SPFeature feature = properties.Feature;
		if (feature == null || !(feature.Parent is SPSite { RootWeb: { } rootWeb }))
		{
			return;
		}
		SPList catalog = rootWeb.GetCatalog(SPListTemplateType.WebPartCatalog);
		if (catalog == null)
		{
			return;
		}
		SPFolder rootFolder = catalog.RootFolder;
		if (rootFolder == null)
		{
			return;
		}
		foreach (string text in webpartsToDelete)
		{
			SPFile sPFile = null;
			try
			{
				sPFile = rootFolder.Files[text];
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1372703u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Webpart '{0}' not found in site '{1}': {2}", text, rootFolder.ParentWeb.Url, ex);
			}
			if (sPFile != null && sPFile.Exists)
			{
				try
				{
					sPFile.Delete();
					ULS.SendTraceTag(1372704u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Webpart '{0}' removed from site '{1}", text, rootFolder.ParentWeb.Url);
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1372705u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Removing webpart '{0}' from site '{1}' failed: {2}", text, rootFolder.ParentWeb.Url, ex2);
				}
			}
		}
	}

	private static void RemoveFiles(SPFeatureReceiverProperties properties, string fileNamesParam)
	{
		ULS.SendTraceTag(1372706u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Removing files...");
		if (properties == null || string.IsNullOrEmpty(fileNamesParam))
		{
			return;
		}
		string[] array = fileNamesParam.Trim().Split('|');
		SPFeature feature = properties.Feature;
		if (feature == null || !(feature.Parent is SPSite { RootWeb: { } rootWeb }))
		{
			return;
		}
		string[] array2 = array;
		foreach (string text in array2)
		{
			string text2 = SPUtility.ConcatUrls(rootWeb.Url, text.Trim());
			SPFile sPFile = null;
			try
			{
				ULS.SendTraceTag(1372707u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Deleting file {0} from web {1}", text2, rootWeb.Url);
				sPFile = rootWeb.GetFile(text2);
			}
			catch
			{
				ULS.SendTraceTag(1372736u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "File {0} not found in site {1}", text2, rootWeb.Url);
			}
			if (sPFile != null && sPFile.Exists)
			{
				try
				{
					sPFile.Delete();
					ULS.SendTraceTag(1372737u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "File {0} removed from site {1}", text2, rootWeb.Url);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1372738u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Failed removing file {0} from site {1} exception: {2}", text2, rootWeb.Url, ex.ToString());
				}
			}
		}
	}
}
