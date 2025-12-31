using System;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("14.0.1.0")]
internal class ConsolidatedSearchCenterSiteActions : Microsoft.Office.Server.Search.Upgrade.SiteAction
{
	private const string _TabName = "TabName";

	private const string _Page = "Page";

	private const string _Comment = "Comments";

	public override string Description => "1.Add tabs list to the SearchCenterLite site template 2.Visual upgrade search center 3.Remove site admin links in search center webs";

	public override void Upgrade()
	{
		base.Log.InfoTag(2474317u, "Enter: ConsolidatedSearchCenterSiteActions:Upgrade()");
		Guid featureId = new Guid("90CD055F-F21F-42c5-B3FE-BB67173583D4");
		foreach (SPWeb allWeb in base.Site.AllWebs)
		{
			if (allWeb == null)
			{
				continue;
			}
			try
			{
				if (!allWeb.WebTemplate.Equals("SRCHCEN", StringComparison.OrdinalIgnoreCase) && !allWeb.WebTemplate.Equals("SRCHCENTERLITE", StringComparison.OrdinalIgnoreCase))
				{
					continue;
				}
				base.Log.InfoTag(2474318u, "Found a SPWeb based on the SRCHCEN or SRCHCENTERLITE site template '{0}'. The UIVersion of SRCHCEN or SRCHCENLITE is: '{1}'", allWeb.Title, allWeb.UIVersion);
				if (allWeb.WebTemplate.Equals("SRCHCENTERLITE", StringComparison.OrdinalIgnoreCase))
				{
					base.Log.InfoTag(2474319u, "The SPWeb is based on SRCHCENTERLITE site template '{0}'", allWeb.Title);
					base.Log.InfoTag(2474320u, "Executing site action 'SearchCenterLiteAddTabsList'");
					string localizedString = SPUtility.GetLocalizedString("$Resources:Microsoft.Office.Server.Search,SearchCenterOnet_SearchCenterListName;", null, allWeb.Language);
					base.Log.InfoTag(2474321u, "Creating tab list: {0}", localizedString);
					if (CreateListIfNotExist(allWeb, localizedString, SPUtility.GetLocalizedString("$Resources:Microsoft.Office.Server.Search,SearchCenterOnet_SearchCenterListDescription;", null, allWeb.Language), 301))
					{
						base.Log.InfoTag(2474322u, "Populating tab list: {0}", localizedString);
						AddTab(allWeb, localizedString, SPUtility.GetLocalizedString("$Resources:Microsoft.Office.Server.Search,DocumentsTab;", null, allWeb.Language), "default.aspx", SPUtility.GetLocalizedString("$Resources:Microsoft.Office.Server.Search,DocumentsTabComment;", null, allWeb.Language));
						AddTab(allWeb, localizedString, SPUtility.GetLocalizedString("$Resources:Microsoft.Office.Server.Search,DocumentsTab;", null, allWeb.Language), "advanced.aspx", SPUtility.GetLocalizedString("$Resources:Microsoft.Office.Server.Search,DocumentsTabComment;", null, allWeb.Language));
						AddTab(allWeb, localizedString, SPUtility.GetLocalizedString("$Resources:Microsoft.Office.Server.Search,PeopleTab;", null, allWeb.Language), "people.aspx", SPUtility.GetLocalizedString("$Resources:Microsoft.Office.Server.Search,PeopleTabComment;", null, allWeb.Language));
					}
					localizedString = SPUtility.GetLocalizedString("$Resources:Microsoft.Office.Server.Search,SearchCenterOnet_SearchResultsListName;", null, allWeb.Language);
					base.Log.InfoTag(2474323u, "Creating tab list: {0}", localizedString);
					if (CreateListIfNotExist(allWeb, localizedString, SPUtility.GetLocalizedString("$Resources:Microsoft.Office.Server.Search,SearchCenterOnet_SearchResultsListDescription;", null, allWeb.Language), 301))
					{
						base.Log.InfoTag(2474324u, "Populating tab list: {0}", localizedString);
						AddTab(allWeb, localizedString, SPUtility.GetLocalizedString("$Resources:Microsoft.Office.Server.Search,DocumentsTab;", null, allWeb.Language), "results.aspx", SPUtility.GetLocalizedString("$Resources:Microsoft.Office.Server.Search,DocumentsTabComment;", null, allWeb.Language));
						AddTab(allWeb, localizedString, SPUtility.GetLocalizedString("$Resources:Microsoft.Office.Server.Search,PeopleTab;", null, allWeb.Language), "peopleresults.aspx", SPUtility.GetLocalizedString("$Resources:Microsoft.Office.Server.Search,PeopleTabComment;", null, allWeb.Language));
					}
					base.Log.InfoTag(2474325u, "Executing site action 'SearchCenterSiteAdminLinks'");
					if (allWeb.Features[featureId] != null)
					{
						base.Log.InfoTag(2474326u, "Attempting feature deactivation for O12SearchUsageLinksFeature");
						allWeb.Features.Remove(featureId, force: true);
						base.Log.InfoTag(2474327u, "O12SearchUsageLinksFeature feature deactivated");
					}
				}
				base.Log.InfoTag(2474328u, "Executing site action 'SearchCenterVisualUpgrade'");
				string text = "/_catalogs/masterpage/minimal.master";
				SPList sPList = (allWeb.IsRootWeb ? allWeb.GetCatalog(SPListTemplateType.MasterPageCatalog) : base.Site.RootWeb.GetCatalog(SPListTemplateType.MasterPageCatalog));
				if (sPList != null)
				{
					string text2 = sPList.RootFolder.ServerRelativeUrl + "/minimal.master";
					text = text2;
				}
				if (allWeb.UIVersion == 4)
				{
					allWeb.CustomMasterUrl = text;
				}
				allWeb.AllProperties["v4customMaster"] = text;
				allWeb.Update();
			}
			catch (Exception ex)
			{
				base.Log.InfoTag(2474329u, "Exception encountered while running the ConsolidatedSearchCenterSiteActions {0}", ex.Message);
			}
			finally
			{
				allWeb.Dispose();
			}
		}
		base.Log.InfoTag(2474330u, "Exit: ConsolidatedSearchCenterSiteActions:Upgrade()");
	}

	private bool CreateListIfNotExist(SPWeb web, string listName, string description, int templateType)
	{
		base.Log.InfoTag(2474331u, "Creating tab list {0} in web {1}", listName, web.Title);
		if (web == null || web.Lists == null)
		{
			base.Log.ErrorTag(2474332u, "Either SPWeb object or its Lists member of the SearchCenterLite site is null");
			return false;
		}
		try
		{
			web.Lists.Add(listName, description, (SPListTemplateType)templateType);
		}
		catch (SPException ex)
		{
			if (ex.ErrorCode == -2130575342)
			{
				base.Log.InfoTag(2474333u, "Tabs list already exists");
			}
			else
			{
				base.Log.ErrorTag(2474334u, "Could not create the tabs list '{0}' in the SearchCenterLite site '{1}', ex={2}", listName, web.Title, ex.Message);
			}
			return false;
		}
		base.Log.InfoTag(2474335u, "Successfuly created tab list {0} in web {1}", listName, web.Title);
		return true;
	}

	private void AddTab(SPWeb web, string listName, string tabName, string page, string comments)
	{
		base.Log.InfoTag(2474336u, "ENTER AddTab(): Adding tab list item (tabName={0}, page={1}, comments={2}) to List={3}", tabName, page, comments, listName);
		if (web == null || string.IsNullOrEmpty(listName) || string.IsNullOrEmpty(tabName) || string.IsNullOrEmpty(page) || string.IsNullOrEmpty(comments))
		{
			base.Log.ErrorTag(2474337u, "AddTab: null or empty value for web, listName, tabName, page, or comment");
			return;
		}
		try
		{
			SPList sPList = web.Lists[listName];
			if (sPList == null)
			{
				base.Log.ErrorTag(2474338u, "AddTab: can't find the list {0} in site {1}", listName, web.Title);
				return;
			}
			SPView defaultView = sPList.DefaultView;
			SPListItemCollection items = sPList.GetItems(defaultView);
			if (items == null)
			{
				base.Log.ErrorTag(2474339u, "AddTab: can't get the list item collection of list {0} in site {1}", listName, web.Title);
				return;
			}
			SPListItem sPListItem = items.Add();
			if (sPListItem == null)
			{
				base.Log.ErrorTag(2474368u, "AddTab: can't add a new tab list item to the list item collection of list {0} in site {1}", listName, web.Title);
				return;
			}
			sPListItem["TabName"] = tabName;
			sPListItem["Page"] = page;
			sPListItem["Comments"] = comments;
			sPListItem.Update();
			base.Log.InfoTag(2474369u, "Succeeded adding the tab list item (tabName={0}, page={1}, comments={2}) to List={3} in site={4}", tabName, page, comments, listName, web.Title);
		}
		catch (SPException ex)
		{
			base.Log.ErrorTag(2474370u, "Caught exception when adding the tab list item in list={0} in site={1}, ex={2}", listName, web.Title, ex.Message);
		}
		base.Log.InfoTag(2474371u, "EXIT AddTab(): Adding tab list item (tabName={0}, page={1}, comments={2}) to List={3}", tabName, page, comments, listName);
	}
}
