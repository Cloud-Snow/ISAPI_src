using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class SearchCenterFilesFeatureReceiver : SPFeatureReceiver
{
	private static Dictionary<string, string> querySuggestionsSourceIDs = new Dictionary<string, string> { { "default.aspx", "8413CD39-2156-4E00-B54D-11EFD9ABDB89" } };

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1979459u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Verbose, "SearchCenterFilesFeatureReceiver FeatureActivating: start");
		SPWeb webFromFeatureReceiverProperties = GetWebFromFeatureReceiverProperties(properties);
		try
		{
			SearchProvisionUtils.ProvisionSearchCenterOOBNavNodes(webFromFeatureReceiverProperties);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1979460u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Unexpected, "SearchCenterFilesFeatureReceiver FeatureActivating: failed due to exception: {0}", ex);
		}
		ULS.SendTraceTag(1979461u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Verbose, "SearchCenterFilesFeatureReceiver FeatureActivating: end");
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		ULS.SendTraceTag(1979462u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Verbose, "SearchCenterFilesFeatureReceiver FeatureUpgrading: start");
		SPWeb webFromFeatureReceiverProperties = GetWebFromFeatureReceiverProperties(properties);
		if (string.IsNullOrEmpty(upgradeActionName))
		{
			throw new ArgumentNullException("upgradeActionName");
		}
		if (upgradeActionName.Equals("ProvisionSearchCenterOOBNavNodes", StringComparison.OrdinalIgnoreCase))
		{
			try
			{
				SearchProvisionUtils.ProvisionSearchCenterOOBNavNodes(webFromFeatureReceiverProperties);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1979463u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Unexpected, "SearchCenterFilesFeatureReceiver FeatureUpgrading: failed due to exception: {0}", ex);
			}
		}
		else if (upgradeActionName.Equals("AddConversationsToSearchCenterOOBNavNodes", StringComparison.OrdinalIgnoreCase))
		{
			try
			{
				AddConversationsToSearchCenterOOBNavNodes(webFromFeatureReceiverProperties);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(2168025u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Unexpected, "SearchCenterFilesFeatureReceiver FeatureUpgrading AddConversationsToSearchCenterOOBNavNodes: failed due to exception: {0}", ex2);
			}
		}
		else if (upgradeActionName.Equals("RemoveConversationsFile", StringComparison.OrdinalIgnoreCase))
		{
			try
			{
				RemoveConversationsFile(webFromFeatureReceiverProperties);
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(2168026u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Unexpected, "SearchCenterFilesFeatureReceiver FeatureUpgrading RemoveConversationsFile: failed due to exception: {0}", ex3);
			}
		}
		else if (upgradeActionName.Equals("RemoveStartCollapsedFromConversationsFile", StringComparison.OrdinalIgnoreCase))
		{
			try
			{
				RemoveStartCollapsedFromConversationsFile(webFromFeatureReceiverProperties);
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(2242519u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Unexpected, "SearchCenterFilesFeatureReceiver FeatureUpgrading RemoveStartCollapsedFromConversationsFile: failed due to exception: {0}", ex4);
				throw ex4;
			}
		}
		else if (upgradeActionName.Equals("SetQuerySuggestionsSourceIDs", StringComparison.OrdinalIgnoreCase))
		{
			try
			{
				SetQuerySuggestionsSourceIDs(webFromFeatureReceiverProperties);
			}
			catch (Exception ex5)
			{
				ULS.SendTraceTag(2394062u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Unexpected, "SearchCenterFilesFeatureReceiver FeatureUpgrading SetQuerySuggestionsSourceIDs: failed due to exception: {0}", ex5);
				throw ex5;
			}
		}
		ULS.SendTraceTag(1979464u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Verbose, "SearchCenterFilesFeatureReceiver FeatureUpgrading: end");
	}

	private static SPWeb GetWebFromFeatureReceiverProperties(SPFeatureReceiverProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (properties.Feature == null)
		{
			throw new ArgumentNullException("properties.Feature");
		}
		if (!(properties.Feature.Parent is SPWeb sPWeb))
		{
			throw new ArgumentNullException("properties.Feature.Parent");
		}
		if (sPWeb.Site == null)
		{
			throw new ArgumentNullException("properties.Feature.Parent.Site");
		}
		if (null == sPWeb.Site.WebApplication)
		{
			throw new ArgumentNullException("properties.Feature.Parent.Site.WebApplication");
		}
		return sPWeb;
	}

	private void AddConversationsToSearchCenterOOBNavNodes(SPWeb web)
	{
		ULS.SendTraceTag(2168027u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Verbose, "Begin AddConversationToSearchCenterOOBNavNodes upgrade action.");
		if (web.Navigation == null)
		{
			throw new ArgumentNullException("web.Navigation");
		}
		if (web.Navigation.SearchNav == null)
		{
			throw new ArgumentNullException("web.Navigation.SearchNav");
		}
		foreach (SPNavigationNode item in web.Navigation.SearchNav)
		{
			if (item.Url.ToUpperInvariant().Contains("PEOPLERESULTS.ASPX"))
			{
				ULS.SendTraceTag(2168028u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Verbose, "AddConversationToSearchCenterOOBNavNodes found peopleresults node; adding conversationresults node.");
				string stringByStringId = Microsoft.Office.Server.Search.StringResourceManager.GetStringByStringId(Microsoft.Office.Server.Search.LocStringId.Nav_Conversations.ToString());
				string url = SPUrlUtility.CombineUrl(SearchProvisionUtils.ResolvePagesListName(web), "conversationresults.aspx");
				SPNavigationNode node = new SPNavigationNode(stringByStringId, url);
				web.Navigation.SearchNav.Add(node, item);
				web.Update();
				break;
			}
		}
		ULS.SendTraceTag(2168029u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Verbose, "End AddConversationToSearchCenterOOBNavNodes upgrade action.");
	}

	private void RemoveConversationsFile(SPWeb web)
	{
		string text = SPUrlUtility.CombineUrl(web.Url, SPUrlUtility.CombineUrl(SearchProvisionUtils.ResolvePagesListName(web), "conversationresults.aspx"));
		try
		{
			SPFile file = web.GetFile(text);
			if (file == null || !file.Exists)
			{
				ULS.SendTraceTag(2168030u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, "RemoveConversationsFile Upgrade: " + text + " does not exist. Skipping page for upgrade.");
				return;
			}
			ULS.SendTraceTag(2168031u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Verbose, "Begin RemoveConversationsFile Upgrade: Attempting to delete " + text + " page.");
			file.Delete();
			ULS.SendTraceTag(2168032u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Verbose, "End RemoveConversationsFile Upgrade: Successfully removed the " + text + " page.");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2168033u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Unexpected, "RemoveConversationsFile Upgrade: Could not delete file" + text + ".[ Exception: " + ex.Message + " ]");
			throw;
		}
	}

	private void RemoveStartCollapsedFromConversationsFile(SPWeb web)
	{
		string text = SPUrlUtility.CombineUrl(web.Url, $"{PageUtility.DefaultPagesListName}/conversationresults.aspx");
		try
		{
			SPFile file = web.GetFile(text);
			if (file == null || !file.Exists)
			{
				ULS.SendTraceTag(2242520u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, "RemoveStartCollapsedFromConversationsFile Upgrade: " + text + " does not exist. Skipping page for upgrade.");
				return;
			}
			ULS.SendTraceTag(2242521u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Verbose, "Begin RemoveStartCollapsedFromConversationsFile Upgrade: Attempting to update refinement configuration for " + text + " page.");
			using (SPLimitedWebPartManager sPLimitedWebPartManager = file.GetLimitedWebPartManager(PersonalizationScope.Shared))
			{
				foreach (Microsoft.SharePoint.WebPartPages.WebPart webPart in sPLimitedWebPartManager.WebParts)
				{
					if (webPart is RefinementScriptWebPart refinementScriptWebPart)
					{
						refinementScriptWebPart.SelectedRefinementControlsJson = refinementScriptWebPart.SelectedRefinementControlsJson.Replace("\"startCollapsed\":false,", "");
						sPLimitedWebPartManager.SaveChanges(refinementScriptWebPart);
						ULS.SendTraceTag(2242522u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "RemoveStartCollapsedFromConversationsFile: Successfully upgraded refinement configuration for " + text + " page to " + refinementScriptWebPart.SelectedRefinementControlsJson);
						break;
					}
				}
			}
			ULS.SendTraceTag(2242523u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Verbose, "End RemoveStartCollapsedFromConversationsFile Upgrade: Successfully updated the refinement configuration for " + text + " page.");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2242524u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Unexpected, "RemoveStartCollapsedFromConversationsFile Upgrade: Could not update refinement config for page " + text + ".[ Exception: " + ex.Message + " ]");
			throw;
		}
	}

	private void SetQuerySuggestionsSourceIDs(SPWeb web)
	{
		if (querySuggestionsSourceIDs == null)
		{
			ULS.SendTraceTag(2394063u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Verbose, "SetQuerySuggestionsSourceIDs Upgrade: No query suggestions source IDs specified in upgrader");
			return;
		}
		foreach (KeyValuePair<string, string> querySuggestionsSourceID in querySuggestionsSourceIDs)
		{
			string text = SPUrlUtility.CombineUrl(web.Url, SPUrlUtility.CombineUrl(PageUtility.DefaultPagesListName, querySuggestionsSourceID.Key));
			try
			{
				SPFile file = web.GetFile(text);
				if (file == null || !file.Exists)
				{
					ULS.SendTraceTag(2394064u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, "SetQuerySuggestionsSourceIDs Upgrade: " + text + " does not exist. Skipping page for upgrade.");
					continue;
				}
				using SPLimitedWebPartManager sPLimitedWebPartManager = file.GetLimitedWebPartManager(PersonalizationScope.Shared);
				foreach (Microsoft.SharePoint.WebPartPages.WebPart webPart in sPLimitedWebPartManager.WebParts)
				{
					if (webPart is SearchBoxScriptWebPart searchBoxScriptWebPart)
					{
						searchBoxScriptWebPart.QuerySuggestionsSourceID = querySuggestionsSourceID.Value;
						sPLimitedWebPartManager.SaveChanges(searchBoxScriptWebPart);
						ULS.SendTraceTag(2394065u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Verbose, "SetQuerySuggestionsSourceIDs Upgrade: Successfully updated query suggestions source id for page " + text);
						break;
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2394066u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Unexpected, "SetQuerySuggestionsSourceIDs Upgrade: Could not update query suggestions source id for page " + text + ".[ Exception: " + ex.Message + " ]");
			}
		}
		ULS.SendTraceTag(2394067u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Verbose, "SetQuerySuggestionsSourceIDs Upgrade: Finished attempting to set query suggestions source id for pages in site " + web.Url);
	}
}
