using System;
using System.IO;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

public static class SPSiteNotebook
{
	internal const string OnenoteProgId = "OneNote.Notebook";

	private const int V_STORE_MAX_FULLURL = 260;

	private const int V_STORE_MAX_LEAFNAME = 128;

	internal const string OriginalNotebookUrlProperty = "OriginalNotebookUrl";

	private const string fileNamePlaceHolder = "%0";

	public static string OriginalNotebookUrl(SPWeb web)
	{
		string text;
		using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("OriginalNotebookURL", TaggingUtilities.ReserveTag(6821836u), TaggingUtilities.ReserveTag(6821837u), TaggingUtilities.ReserveTag(6821838u)))
		{
			if (web == null)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6821839u), "Parameter 'web' is null");
				throw new ArgumentNullException("web");
			}
			if (web.Features[Guid.Parse("F151BB39-7C3B-414F-BB36-6BF18872052F")] == null)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6821840u), "Parameter 'web' does not have an activated Site Notebook feature");
				throw new ArgumentException("Parameter 'web' must have an activated Site Notebook feature", "web");
			}
			text = TryGetNotebookUrlFromWebProperties(web);
			if (string.IsNullOrEmpty(text))
			{
				text = LinkUrl(web);
				if (string.IsNullOrEmpty(text))
				{
					ProvisionNotebook(web);
					text = LinkUrl(web);
				}
				SetNotebookUrlInWebProperties(web, text);
				sPReliabilityMonitor.Success();
			}
			else
			{
				sPReliabilityMonitor.Success();
			}
		}
		return text;
	}

	private static string TryGetNotebookUrlFromWebProperties(SPWeb web)
	{
		if (web.AllProperties.Contains("OriginalNotebookUrl"))
		{
			return (string)web.AllProperties["OriginalNotebookUrl"];
		}
		return null;
	}

	private static void SetNotebookUrlInWebProperties(SPWeb web, string url)
	{
		if (web == null)
		{
			ULS.SendTraceTag(6632129u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SetNotebookUrlInWebProperties failed: web is null");
			return;
		}
		if (string.IsNullOrEmpty(url))
		{
			ULS.SendTraceTag(6632130u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SetNotebookUrlInWebProperties failed: notebook URL is null or empty");
			return;
		}
		ULS.SendTraceTag(6632131u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SetNotebookUrlInWebProperties for web {0}, notebookUrl {1}", web.Url, url);
		bool allowUnsafeUpdates = web.AllowUnsafeUpdates;
		using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.AddAndCustomizePages))
		{
			try
			{
				web.AllowUnsafeUpdates = true;
				web.AllProperties["OriginalNotebookUrl"] = url;
				web.Update();
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(6632132u, ULSCat.msoulscat_WSS_General, ex, "SetNotebookUrlInWebProperties: Unhandled exception while updating the web property");
			}
			finally
			{
				web.AllowUnsafeUpdates = allowUnsafeUpdates;
			}
		}
	}

	public static string GetNotebookLocationUrl(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (web.Features[Guid.Parse("F151BB39-7C3B-414F-BB36-6BF18872052F")] == null)
		{
			throw new ArgumentException("Parameter 'web' must have an activated Site Notebook feature", "web");
		}
		SPListItem siteNotebookItem = GetSiteNotebookItem(web);
		return SPUrlUtility.CombineUrl(web.Url, siteNotebookItem.Url);
	}

	private static string NotebookFileName(SPWeb web)
	{
		string text = SPResource.GetString(web.UICulture, "SiteNotebook");
		if (text.Contains("%0"))
		{
			text = text.Replace("%0", web.Title);
		}
		SPList sPList = web.Lists.EnsureSiteAssetsLibrary();
		int length = sPList.RootFolderUrl.Length;
		if (!SPUrlUtility.IsLegalFileName(text) || text.Length > 128 || text.Length + length + 1 > 260)
		{
			text = SPResource.GetString(web.UICulture, "SiteNotebookAltTitle");
		}
		return text.Trim();
	}

	internal static void ProvisionNotebook(SPWeb web)
	{
		try
		{
			ULS.SendTraceTag(4310789u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Provisioning Notebook: ProvisionNotebook, web Url: {0}", web.Url);
			SPList sPList = web.Lists.EnsureSiteAssetsLibrary();
			ULS.SendTraceTag(4310790u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Provisioning Notebook: ProvisionNotebook, site assets Url: {0}", (sPList != null) ? sPList.RootFolder.ServerRelativeUrl : "[[null]]");
			string text = NotebookFileName(web);
			ULS.SendTraceTag(4310791u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Provisioning Notebook: ProvisionNotebook, notebookName: {0}", text);
			SPListItemCollection itemsByTitle = sPList.GetItemsByTitle(text, 1u);
			if (itemsByTitle.Count == 0)
			{
				ULS.SendTraceTag(4310792u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Provisioning Notebook: Notebook not found so creating a new one, folder: {0}, name: {1}", sPList.RootFolder.ServerRelativeUrl, text);
				SPListItem sPListItem = sPList.AddItem(sPList.RootFolder.ServerRelativeUrl, SPFileSystemObjectType.Folder, text);
				if (sPListItem.IsNew)
				{
					sPListItem.SortType = SPFileSystemObjectType.File;
				}
				sPListItem.ProgId = "OneNote.Notebook";
				sPListItem.Update();
				ULS.SendTraceTag(4310793u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Provisioning Notebook: notebook Item Update succeeded.");
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(4310794u, ULSCat.msoulscat_WSS_General, ex, "Provisioning Notebook: Unhandled exception while provisioning the site notebook.");
			throw;
		}
	}

	internal static void AddLink(SPWeb web)
	{
		ULS.SendTraceTag(4310795u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Provisioning Notebook: Adding link, web.URL: {0}", web.Url);
		string title = SPResource.GetString(web.UICulture, "SiteNotebookLink");
		SPNavigationNode sPNavigationNode = FindNotebookLink(web);
		if (sPNavigationNode == null && WebHasNav(web))
		{
			ULS.SendTraceTag(4310796u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Provisioning Notebook: this web has a nav but no site notebook link found");
			SPNavigationNode sPNavigationNode2 = FindHomeLink(web);
			string url = LinkUrl(web);
			sPNavigationNode = new SPNavigationNode(title, "$Resources:core,SiteNotebookLink", url);
			if (sPNavigationNode2 != null)
			{
				web.Navigation.QuickLaunch.Add(sPNavigationNode, sPNavigationNode2);
				ULS.SendTraceTag(4310797u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Provisioning Notebook: homelink node found and added our node after the homelink node, node.title: {0}, node.url: {1}, homeNode.Title: {2}, homeNode.Url: {3}", sPNavigationNode.Title, sPNavigationNode.Url, sPNavigationNode2.Title, sPNavigationNode2.Url);
			}
			else
			{
				web.Navigation.QuickLaunch.AddAsFirst(sPNavigationNode);
				ULS.SendTraceTag(4310798u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Provisioning Notebook: homelink node NOT found so added our node as first, node.title: {0}, node.url: {1}", sPNavigationNode.Title, sPNavigationNode.Url);
			}
			SetNotebookUrlInWebProperties(web, url);
		}
	}

	internal static void RemoveLink(SPWeb web)
	{
		ULS.SendTraceTag(4310799u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Provisioning Notebook: Removing link from here: {0}", web.Url);
		SPNavigationNode sPNavigationNode = FindNotebookLink(web);
		if (sPNavigationNode != null)
		{
			ULS.SendTraceTag(4310800u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Provisioning Notebook: Found the notebook node and deleting it, node.title: {0}, node.url: {1}", sPNavigationNode.Title, sPNavigationNode.Url);
			web.Navigation.QuickLaunch.Delete(sPNavigationNode);
		}
		RemoveNotebookUrlProperty(web);
	}

	private static SPNavigationNode FindLinkByTitle(SPWeb web, string linkTitle)
	{
		if (WebHasNav(web))
		{
			foreach (SPNavigationNode item in web.Navigation.QuickLaunch)
			{
				if (item != null)
				{
					ULS.SendTraceTag(4310801u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Looking for Notebook link by title, node.Title: {0}, node.TitleResource.Name: {1}, node.TitleResource.Value: {2}, linkTitle: {3}", item.Title, item.TitleResource.Name, item.TitleResource.Value, linkTitle);
					if (item.Title == linkTitle)
					{
						return item;
					}
				}
			}
		}
		return null;
	}

	private static SPNavigationNode FindNotebookLink(SPWeb web)
	{
		string text = SPResource.GetString(web.UICulture, "SiteNotebookLink");
		if (web.Site.CompatibilityLevel >= 15)
		{
			return FindLinkByTitle(web, text);
		}
		if (WebHasNav(web))
		{
			SPNavigationNode sPNavigationNode = web.Navigation.QuickLaunch[0];
			if (sPNavigationNode != null && sPNavigationNode.Title == text)
			{
				return sPNavigationNode;
			}
		}
		return null;
	}

	private static SPNavigationNode FindHomeLink(SPWeb web)
	{
		if (WebHasNav(web))
		{
			return web.Navigation.GetNodeById(1031);
		}
		return null;
	}

	private static bool WebHasNav(SPWeb web)
	{
		if (web.Navigation != null && web.Navigation.QuickLaunch != null)
		{
			return true;
		}
		return false;
	}

	private static SPListItem GetSiteNotebookItem(SPWeb web)
	{
		SPList sPList = web.Lists.EnsureSiteAssetsLibrary();
		if (sPList == null)
		{
			return null;
		}
		string additionalNodes = NotebookFileName(web);
		return web.GetListItem(SPUrlUtility.CombineUrl(sPList.RootFolder.ServerRelativeUrl, additionalNodes));
	}

	private static string LinkUrl(SPWeb web)
	{
		SPListItem sPListItem;
		try
		{
			sPListItem = GetSiteNotebookItem(web);
		}
		catch (FileNotFoundException ex)
		{
			ULS.SendExceptionTag(6821841u, ULSCat.msoulscat_WSS_General, ex, "Failed to get the Site Notebook for web {0}. The notebook may have been moved, renamed, or deleted, or the web title may have changed", web.ID);
			sPListItem = null;
		}
		if (sPListItem == null)
		{
			return string.Empty;
		}
		return SPWOPIHost.GetFrameUrl(sPListItem, SPWOPIAction.EditNew);
	}

	private static void RemoveNotebookUrlProperty(SPWeb web)
	{
		try
		{
			if (web.AllProperties.ContainsKey("OriginalNotebookUrl"))
			{
				web.AllProperties.Remove("OriginalNotebookUrl");
				web.Update();
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(6632133u, ULSCat.msoulscat_WSS_General, ex, "RemoveNotebookUrlProperty: Unhandled exception while updating the web property");
		}
	}
}
