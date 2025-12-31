using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using System.Text;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using System.Xml.Linq;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class ProjectFunctionalityFeatureReceiver : SPFeatureReceiver
{
	private enum WikiType
	{
		NotWiki,
		Wiki,
		EnterpriseWiki
	}

	private const string WikiPageZoneId = "wpz";

	private const string WikiPublishingField = "PublishingPageContent";

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		base.FeatureActivated(properties);
		SPWeb sPWeb = (SPWeb)properties.Feature.Parent;
		CreateDocumentLibraryIfNecessary(sPWeb);
		SPList taskList = CreateTaskListIfNecessary(sPWeb);
		CreateEventListIfNecessary(sPWeb);
		AddHomePageContent(sPWeb, taskList);
		SPList sPList = sPWeb.Lists.EnsureSiteAssetsLibrary();
		ArrangeLeftNavLinks(sPWeb);
		ULS.ShipAssertTag(1713365u, ULSCat.msoulscat_SPS_WebParts, sPList != null, "EnsureSiteAssetsLibrary didn't return a list.");
	}

	private static void ArrangeLeftNavLinks(SPWeb web)
	{
		ULS.SendTraceTag(2412800u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Verbose, "Starts to reorder left nav links");
		SPNavigationNode sPNavigationNode = FindNavigationNodeByTitle(web, "$Resources:core,category_Recent;");
		if (sPNavigationNode != null)
		{
			if (sPNavigationNode.Children.Count == 0)
			{
				ULS.SendTraceTag(2451456u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Verbose, "QuickLanch has no elemements, removing recent node");
				web.Navigation.QuickLaunch.Delete(sPNavigationNode);
			}
			else
			{
				ULS.SendTraceTag(2427041u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Verbose, "QuickLanch has elemements, moving recent node");
				sPNavigationNode.MoveToLast(web.Navigation.QuickLaunch);
			}
		}
		SPNavigationNode sPNavigationNode2 = FindNavigationNodeByTitle(web, "$Resources:core,shareddocuments_Title_15;");
		SPNavigationNode sPNavigationNode3 = FindNavigationNodeByTitle(web, "$Resources:core,taskList;");
		checked
		{
			if (sPNavigationNode3 != null && web.Navigation.QuickLaunch.Count > 1)
			{
				ULS.SendTraceTag(2412803u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Verbose, "Reorder documents task list");
				web.Navigation.QuickLaunch.Delete(sPNavigationNode3);
				if (sPNavigationNode2 != null)
				{
					web.Navigation.QuickLaunch.Add(sPNavigationNode3, sPNavigationNode2);
				}
				else
				{
					web.Navigation.QuickLaunch.Add(sPNavigationNode3, web.Navigation.QuickLaunch[web.Navigation.QuickLaunch.Count - 1]);
				}
			}
			SPNavigationNode sPNavigationNode4 = FindNavigationNodeByTitle(web, "$Resources:core,calendarList;");
			if (sPNavigationNode4 != null && web.Navigation.QuickLaunch.Count > 1)
			{
				ULS.SendTraceTag(2412804u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Verbose, "Reorder documents calendar");
				web.Navigation.QuickLaunch.Delete(sPNavigationNode4);
				if (sPNavigationNode3 != null)
				{
					web.Navigation.QuickLaunch.Add(sPNavigationNode4, sPNavigationNode3);
				}
				else if (sPNavigationNode2 != null)
				{
					web.Navigation.QuickLaunch.Add(sPNavigationNode4, sPNavigationNode2);
				}
				else
				{
					web.Navigation.QuickLaunch.Add(sPNavigationNode4, web.Navigation.QuickLaunch[web.Navigation.QuickLaunch.Count - 1]);
				}
			}
			web.Update();
		}
	}

	private static SPNavigationNode FindNavigationNodeByTitle(SPWeb web, string title)
	{
		return web.Navigation.QuickLaunch.Cast<SPNavigationNode>().FirstOrDefault((SPNavigationNode node) => node.Title == SPUtility.GetLocalizedString(title, null, web.Language));
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		base.FeatureDeactivating(properties);
		SPWeb web = (SPWeb)properties.Feature.Parent;
		RemoveHomePageContent(web);
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		base.FeatureUpgrading(properties, upgradeActionName, parameters);
		SPWeb web = (SPWeb)properties.Feature.Parent;
		if (upgradeActionName == "ReorderNavLinks")
		{
			ArrangeLeftNavLinks(web);
		}
	}

	private static void AddHomePageContent(SPWeb web, SPList taskList)
	{
		SPFile defaultPage = GetDefaultPage(web);
		if (defaultPage == null || !defaultPage.Exists)
		{
			return;
		}
		bool flag = false;
		if (defaultPage.RequiresCheckout && defaultPage.CheckOutType == SPFile.SPCheckOutType.None)
		{
			defaultPage.CheckOut();
			flag = true;
		}
		try
		{
			if (!defaultPage.RequiresCheckout || defaultPage.CheckedOutByUser.ID == web.CurrentUser.ID)
			{
				ProjectSummaryWebPart projectSummaryWebPart = new ProjectSummaryWebPart();
				projectSummaryWebPart.Title = "$Resources:spscore,ProjectSummaryWebPartTitle;";
				projectSummaryWebPart.Description = "$Resources:spscore,ProjectSummaryWebPartDescription;";
				projectSummaryWebPart.ChromeType = PartChromeType.None;
				projectSummaryWebPart.UpdateTargetWeb(web);
				projectSummaryWebPart.PrimaryTaskListUrl = taskList.RootFolder.Url;
				projectSummaryWebPart.ListId = taskList.ID;
				projectSummaryWebPart.CreateDefaultPanels(web);
				WikiType wikiType = IsWikiPage(defaultPage);
				switch (wikiType)
				{
				case WikiType.NotWiki:
					AddWebPartToWebPartPage(defaultPage, projectSummaryWebPart);
					break;
				case WikiType.Wiki:
				case WikiType.EnterpriseWiki:
					AddWebPartToWikiPage(defaultPage, projectSummaryWebPart, wikiType);
					break;
				default:
					ULS.ShipAssertTag(1915092u, ULSCat.msoulscat_SPS_WebParts, false, "Type not known {0}", wikiType);
					break;
				}
			}
			else
			{
				ULS.SendTraceTag(2483930u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Monitorable, "Home page at {0} is already checked out by {1}. Continuing to add project functionality without adding a Project Summary webpart.", defaultPage.Url, defaultPage.CheckedOutByUser.Name);
			}
		}
		finally
		{
			if (flag)
			{
				defaultPage.CheckIn(string.Empty);
			}
		}
	}

	private static void AddWebPartToWebPartPage(SPFile file, Microsoft.SharePoint.WebPartPages.WebPart webPart)
	{
		using SPLimitedWebPartManager sPLimitedWebPartManager = file.GetLimitedWebPartManager(PersonalizationScope.Shared);
		if (FindAlreadyAddedWebParts(sPLimitedWebPartManager).Any())
		{
			return;
		}
		string zoneId = "Top";
		if (sPLimitedWebPartManager.WebParts != null && sPLimitedWebPartManager.WebParts.Count > 0)
		{
			Microsoft.SharePoint.WebPartPages.WebPart webPart2 = sPLimitedWebPartManager.WebParts.OfType<Microsoft.SharePoint.WebPartPages.WebPart>().FirstOrDefault((Microsoft.SharePoint.WebPartPages.WebPart existingWebPart) => !string.IsNullOrEmpty(existingWebPart.ZoneID));
			if (webPart2 != null)
			{
				zoneId = webPart2.ZoneID;
			}
		}
		using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.AddAndCustomizePages))
		{
			sPLimitedWebPartManager.AddWebPart(webPart, zoneId, 0);
			file.Update();
		}
	}

	private static void AddWebPartToWikiPage(SPFile file, Microsoft.SharePoint.WebPartPages.WebPart webPart, WikiType type)
	{
		SPListItem listItem = file.GetListItem("WikiField");
		string wikiContent = GetWikiContent(listItem, type);
		if (string.IsNullOrEmpty(wikiContent))
		{
			throw new InvalidOperationException("The WikiField contents of the home page is empty.");
		}
		webPart.ID = "g_" + Guid.NewGuid().ToString().Replace('-', '_');
		using SPLimitedWebPartManager sPLimitedWebPartManager = file.GetLimitedWebPartManager(PersonalizationScope.Shared);
		if (FindAlreadyAddedWebParts(sPLimitedWebPartManager).Any())
		{
			return;
		}
		sPLimitedWebPartManager.AddWebPart(webPart, "wpz", 0);
		XElement xElement = null;
		XElement xElement2 = null;
		ULS.SendTraceTag(2213537u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Verbose, "Tries to parse wiki content");
		try
		{
			xElement2 = XElement.Parse("<root>" + wikiContent + "</root>");
		}
		catch (XmlException)
		{
			ULS.SendTraceTag(2213538u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Medium, "Failed to parse '{0}' as an XML", wikiContent);
		}
		if (xElement2 != null)
		{
			Queue<XElement> queue = new Queue<XElement>();
			queue.Enqueue(xElement2);
			while (queue.Count > 0)
			{
				XElement xElement3 = queue.Dequeue();
				if (xElement3.Name == "div")
				{
					XAttribute xAttribute = xElement3.Attribute("class");
					if (xAttribute != null && xAttribute.Value.Contains("ms-rte-layoutszone-inner"))
					{
						xElement = xElement3;
						break;
					}
				}
				foreach (XElement item in xElement3.Elements())
				{
					queue.Enqueue(item);
				}
			}
		}
		if (xElement != null)
		{
			ULS.SendTraceTag(2213539u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Verbose, "Layout node found");
			string text = default(Guid).ToString();
			xElement.AddFirst(new XElement("div", text));
			wikiContent = xElement2.ToString();
			wikiContent = wikiContent.Substring(6, checked(wikiContent.Length - 13)).Replace(text, RenderWebPartForWikiPage(webPart, createLayout: false));
		}
		else
		{
			ULS.SendTraceTag(2213568u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Verbose, "Layout node not found");
			wikiContent = wikiContent.Insert(0, RenderWebPartForWikiPage(webPart, createLayout: true));
		}
		SetWikiContent(listItem, type, wikiContent);
		listItem.SystemUpdate(incrementListItemVersion: false);
	}

	private static void SetWikiContent(SPListItem item, WikiType type, string contents)
	{
		switch (type)
		{
		case WikiType.Wiki:
			item[SPBuiltInFieldId.WikiField] = contents;
			break;
		case WikiType.EnterpriseWiki:
			item["PublishingPageContent"] = contents;
			break;
		}
	}

	private static string GetWikiContent(SPListItem item, WikiType type)
	{
		string result = null;
		switch (type)
		{
		case WikiType.Wiki:
			result = item[SPBuiltInFieldId.WikiField] as string;
			break;
		case WikiType.EnterpriseWiki:
			result = item["PublishingPageContent"] as string;
			break;
		default:
			ULS.ShipAssertTag(1915093u, ULSCat.msoulscat_SPS_WebParts, false, "The type {0} is not a wiki type", type);
			break;
		}
		return result;
	}

	private static SPList CreateEventListIfNecessary(SPWeb web)
	{
		string text = SPUtility.ConcatUrls(SPUtility.GetLocalizedString("$Resources:core,lists_Folder;", null, web.Language), SPUtility.GetLocalizedString("$Resources:core,calendar_Folder;", null, web.Language));
		SPList sPList = FindAnyList(web, ProjectSite.EventListFeatureUid, text, SPUtility.GetLocalizedString("$Resources:core,calendarList;", null, web.Language));
		if (sPList == null)
		{
			string title = "$Resources:core,calendarList;";
			sPList = CreateList(web, title, text, ProjectSite.EventListFeatureUid, 106);
		}
		return sPList;
	}

	private static SPList CreateDocumentLibraryIfNecessary(SPWeb web)
	{
		string localizedString = SPUtility.GetLocalizedString("$Resources:core,shareddocuments_Folder;", null, web.Language);
		SPList sPList = FindExactList(web, localizedString, SPUtility.GetLocalizedString("$Resources:core,shareddocuments_Title_15;", null, web.Language));
		if (sPList == null)
		{
			string title = "$Resources:core,shareddocuments_Title_15;";
			sPList = CreateList(web, title, localizedString, ProjectSite.DocumentLibraryFeatureUid, 101);
		}
		return sPList;
	}

	private static SPList CreateList(SPWeb web, string title, string baseUrl, Guid featureUid, int contentTypeId)
	{
		string url = baseUrl;
		int num = 0;
		while (web.Lists.OfType<SPList>().Any((SPList list) => string.Equals(list.RootFolder.Url, url, StringComparison.OrdinalIgnoreCase)))
		{
			num = checked(num + 1);
			url = string.Format(CultureInfo.InvariantCulture, SPUtility.GetLocalizedString("$Resources:spscore,General_ListUrlWithNumber;", null, web.Language), new object[2] { baseUrl, num });
			if (num > 100)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, "Could not find a list url based on {0} to create a list (tried 100 variations).", new object[1] { baseUrl }));
			}
		}
		if (num != 0)
		{
			url = string.Format(CultureInfo.InvariantCulture, SPUtility.GetLocalizedString("$Resources:spscore,General_ListTitleWithNumber;", null, web.Language), new object[2] { baseUrl, num });
			title = title + " " + num;
		}
		Guid uniqueID = web.Lists.Add(title, null, url, featureUid.ToString(), contentTypeId, null, SPListTemplate.QuickLaunchOptions.On);
		SPList sPList = web.Lists[uniqueID];
		sPList.OnQuickLaunch = true;
		sPList.Update();
		return sPList;
	}

	private static SPList CreateTaskListIfNecessary(SPWeb web)
	{
		string text = SPUtility.ConcatUrls(SPUtility.GetLocalizedString("$Resources:core,lists_Folder;", null, web.Language), SPUtility.GetLocalizedString("$Resources:core,tasks_Folder;", null, web.Language));
		SPList sPList = FindAnyList(web, ProjectSite.TaskListFeatureUid, text, SPUtility.GetLocalizedString("$Resources:core,taskList;", null, web.Language));
		if (sPList == null)
		{
			string title = "$Resources:core,taskList;";
			sPList = CreateList(web, title, text, ProjectSite.TaskListFeatureUid, 171);
		}
		return sPList;
	}

	private static IList<ProjectSummaryWebPart> FindAlreadyAddedWebParts(SPLimitedWebPartManager webPartManager)
	{
		return webPartManager.WebParts.OfType<ProjectSummaryWebPart>().ToList();
	}

	private static SPList FindAnyList(SPWeb web, Guid featureUid, string listUrl, string title)
	{
		SPList sPList = FindExactList(web, listUrl, title);
		if (sPList == null || sPList.TemplateFeatureId != featureUid)
		{
			sPList = ProjectSite.FindDefaultList(web, featureUid);
		}
		return sPList;
	}

	private static SPList FindExactList(SPWeb web, string listUrl, string title)
	{
		return web.Lists.OfType<SPList>().FirstOrDefault((SPList currentList) => string.Equals(currentList.RootFolder.Url, listUrl, StringComparison.OrdinalIgnoreCase) || string.Equals(currentList.Title, title, StringComparison.OrdinalIgnoreCase));
	}

	private static SPFile GetDefaultPage(SPWeb web)
	{
		string strUrl = ((web.RootFolder != null && !string.IsNullOrEmpty(web.RootFolder.WelcomePage)) ? web.RootFolder.WelcomePage : "default.aspx");
		return web.GetFile(strUrl);
	}

	private static void RemoveHomePageContent(SPWeb web)
	{
		SPFile defaultPage = GetDefaultPage(web);
		if (defaultPage != null && defaultPage.Exists)
		{
			WikiType wikiType = IsWikiPage(defaultPage);
			switch (wikiType)
			{
			case WikiType.NotWiki:
				RemoveWebPartFromWebPartPage(defaultPage);
				break;
			case WikiType.Wiki:
			case WikiType.EnterpriseWiki:
				RemoveWebPartFromWikiPage(defaultPage, wikiType);
				break;
			default:
				ULS.ShipAssertTag(1915094u, ULSCat.msoulscat_SPS_WebParts, false, "Type not known {0}", wikiType);
				break;
			}
		}
	}

	private static void RemoveWebPartFromWebPartPage(SPFile file)
	{
		using SPLimitedWebPartManager sPLimitedWebPartManager = file.GetLimitedWebPartManager(PersonalizationScope.Shared);
		IList<ProjectSummaryWebPart> list = FindAlreadyAddedWebParts(sPLimitedWebPartManager);
		if (!list.Any())
		{
			return;
		}
		foreach (ProjectSummaryWebPart item in list)
		{
			sPLimitedWebPartManager.DeleteWebPart(item);
		}
		file.Update();
	}

	private static void RemoveWebPartFromWikiPage(SPFile file, WikiType type)
	{
		SPListItem listItem = file.GetListItem("WikiField");
		string text = GetWikiContent(listItem, type);
		if (string.IsNullOrEmpty(text))
		{
			throw new InvalidOperationException("The WikiField contents of the home page is empty.");
		}
		using SPLimitedWebPartManager sPLimitedWebPartManager = file.GetLimitedWebPartManager(PersonalizationScope.Shared);
		IEnumerable<ProjectSummaryWebPart> enumerable = FindAlreadyAddedWebParts(sPLimitedWebPartManager);
		if (!enumerable.Any())
		{
			return;
		}
		foreach (ProjectSummaryWebPart item in enumerable)
		{
			sPLimitedWebPartManager.DeleteWebPart(item);
			string text2 = RenderWebPartForWikiPage(item, createLayout: false);
			int num = text.IndexOf(text2, StringComparison.Ordinal);
			if (num != -1)
			{
				text = text.Remove(num, text2.Length);
			}
			else
			{
				ULS.SendTraceTag(1683606u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Medium, "We could not find the project dashboard webpart on the wiki homepage for this site, so we are not removing anything.");
			}
		}
		SetWikiContent(listItem, type, text);
		listItem.SystemUpdate(incrementListItemVersion: false);
	}

	private static string RenderWebPartForWikiPage(Microsoft.SharePoint.WebPartPages.WebPart webPart, bool createLayout)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (!webPart.ID.StartsWith("g_", StringComparison.Ordinal) || !Guid.TryParse(webPart.ID.Substring(2).Replace('_', '-'), out var result))
		{
			ULS.SendTraceTag(1683607u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Medium, "The specified webpart's ID ({0}) was not in the proper format, so we could not render it into HTML for the wiki homepage.", webPart.ID);
			return null;
		}
		string value = result.ToString();
		if (createLayout)
		{
			stringBuilder.Append("<table id=\"layoutsTable\" style=\"width&#58;100%\"><tbody><tr style=\"vertical-align&#58;top\"><td style=\"width&#58;100%\">");
			stringBuilder.Append("<div class=\"ms-rte-layoutszone-outer\" style=\"width&#58;100%\"><div class=\"ms-rte-layoutszone-inner\" style=\"min-height&#58;60px;word-wrap&#58;break-word\">");
		}
		stringBuilder.Append("<span>");
		stringBuilder.Append("<span>");
		stringBuilder.Append("<div class=\"ms-rtestate-read ms-rte-wpbox\"><div class=\"ms-rtestate-read ");
		stringBuilder.Append(value);
		stringBuilder.Append("\" id=\"div_");
		stringBuilder.Append(value);
		stringBuilder.Append("\"></div>");
		stringBuilder.Append("<div class=\"ms-rtestate-read\" id=\"vid_");
		stringBuilder.Append(value);
		stringBuilder.Append("\" style=\"display:none\"></div>");
		stringBuilder.Append("</div>");
		stringBuilder.Append("</span>");
		stringBuilder.Append("</span>");
		stringBuilder.Append("<p> </p>");
		if (createLayout)
		{
			stringBuilder.Append("</div></div>");
			stringBuilder.Append("</td></tr></tbody></table><span id=\"layoutsData\" style=\"display&#58;none\">false,false,1</span>");
		}
		return stringBuilder.ToString();
	}

	private static WikiType IsWikiPage(SPFile file)
	{
		if (file != null && file.Exists && file.InDocumentLibrary)
		{
			SPListItem listItem = file.GetListItem("WikiField");
			if (listItem != null)
			{
				if (listItem.Fields.Contains(SPBuiltInFieldId.WikiField) && !string.IsNullOrEmpty(listItem[SPBuiltInFieldId.WikiField] as string))
				{
					return WikiType.Wiki;
				}
				if (listItem.Fields.ContainsField("PublishingPageContent") && !string.IsNullOrEmpty(listItem["PublishingPageContent"] as string))
				{
					return WikiType.EnterpriseWiki;
				}
			}
		}
		return WikiType.NotWiki;
	}

	internal static void AddSiteFeedWebPartToProjectHomePage(SiteFeedWebPart webpart, SPWeb web)
	{
		SPFile defaultPage = GetDefaultPage(web);
		if (defaultPage == null || !defaultPage.Exists)
		{
			return;
		}
		if (IsWikiPage(defaultPage) == WikiType.NotWiki)
		{
			ULS.SendTraceTag(2462615u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Verbose, "Adding site feed webpart to non wiki page");
			using SPLimitedWebPartManager sPLimitedWebPartManager = defaultPage.GetLimitedWebPartManager(PersonalizationScope.Shared);
			sPLimitedWebPartManager.AddWebPart(webpart, "Left", 999);
			if (sPLimitedWebPartManager.WebParts.OfType<Microsoft.SharePoint.WebPartPages.WebPart>().FirstOrDefault((Microsoft.SharePoint.WebPartPages.WebPart existingWebPart) => existingWebPart.GetType() == typeof(XsltListViewWebPart)) is XsltListViewWebPart xsltListViewWebPart)
			{
				xsltListViewWebPart.ViewId = 50;
				xsltListViewWebPart.ViewGuid = string.Empty;
				xsltListViewWebPart.InplaceSearchEnabled = false;
				xsltListViewWebPart.DisableViewSelectorMenu = true;
				xsltListViewWebPart.DisableSaveAsNewViewButton = true;
				sPLimitedWebPartManager.MoveWebPart(xsltListViewWebPart, "Right", 0);
				sPLimitedWebPartManager.SaveChanges(xsltListViewWebPart);
			}
			defaultPage.Update();
			return;
		}
		ULS.ShipAssertTag(2462616u, ULSCat.msoulscat_SPS_WebParts, false, "AddSiteFeedWebPartToProjectHomePage called for a wiki page.");
	}
}
