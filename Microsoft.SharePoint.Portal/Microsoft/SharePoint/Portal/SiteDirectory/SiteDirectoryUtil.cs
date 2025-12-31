using System;
using System.Globalization;
using System.IO;
using System.Net;
using System.Web;
using System.Xml;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Security;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Portal.Administration;
using Microsoft.SharePoint.Portal.SiteAdmin;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.SiteDirectory;

internal class SiteDirectoryUtil
{
	internal const string WebsWSUrl = "_vti_bin/webs.asmx";

	internal const string ListsWSUrl = "_vti_bin/lists.asmx";

	internal const string WebLanguageAttribute = "Language";

	internal const string ListTemplateAttribute = "ServerTemplate";

	internal const string ListTitleAttribute = "Title";

	private const string SiteDirWebLanguageKey = "SiteDirWebLanguage";

	public const string SiteDir_LocalSiteDirectorySiteId = "DefaultSiteDirectorySiteId";

	public const string SiteDir_LocalSiteDirectoryWebId = "DefaultSiteDirectoryWebId";

	internal static uint SiteDirWebLanguage
	{
		get
		{
			if (HttpContext.Current != null && HttpContext.Current.Items.Contains("SiteDirWebLanguage"))
			{
				return (uint)HttpContext.Current.Items["SiteDirWebLanguage"];
			}
			uint num = checked((uint)CultureInfo.CurrentUICulture.LCID);
			SPWeb web = SPContext.Current.Web;
			if (web != null)
			{
				SPWeb rootWeb = web;
				if (!web.IsRootWeb)
				{
					rootWeb = web.Site.RootWeb;
				}
				string localSiteDirectoryLocation = GetLocalSiteDirectoryLocation(rootWeb);
				if (!string.IsNullOrEmpty(localSiteDirectoryLocation))
				{
					using SPWeb sPWeb = web.Site.OpenWeb(localSiteDirectoryLocation);
					num = sPWeb.Language;
				}
			}
			if (HttpContext.Current != null)
			{
				HttpContext.Current.Items["SiteDirWebLanguage"] = num;
			}
			return num;
		}
	}

	internal static string CategoriesViewDisplayName => SPUtility.GetLocalizedString("$Resources:spscore,SitesList_CategoriesViewName_Text", null, SiteDirWebLanguage);

	internal static string SplitLinksContentTypeUrl(object urlValue)
	{
		if (!(urlValue is string { Length: not 0 } text))
		{
			return null;
		}
		int length = text.IndexOf(',');
		string url = text.Substring(0, length).Trim();
		return ServerApplication.GetMappedUrl(ServerApplication.GetCanonicalUrl(url));
	}

	internal static SPList GetSiteDirectoryList(SPWeb currentWeb)
	{
		SPListCollection lists = currentWeb.Lists;
		if (lists == null)
		{
			return null;
		}
		foreach (SPList item in lists)
		{
			if (item != null)
			{
				int baseTemplate = (int)item.BaseTemplate;
				if (baseTemplate == 300)
				{
					return item;
				}
			}
		}
		return null;
	}

	internal static SPList GetTabsList(SPWeb currentWeb)
	{
		SPListCollection lists = currentWeb.Lists;
		if (lists == null)
		{
			return null;
		}
		foreach (SPList item in lists)
		{
			if (item != null)
			{
				int baseTemplate = (int)item.BaseTemplate;
				if (baseTemplate == 301)
				{
					return item;
				}
			}
		}
		return null;
	}

	internal static SPView GetViewHierarchy(string viewUrl, out SPWeb currentWeb, out SPList list)
	{
		if (string.IsNullOrEmpty(viewUrl))
		{
			throw new ArgumentNullException("viewUrl");
		}
		SPSite sPSite = new SPSite(viewUrl);
		currentWeb = sPSite.OpenWeb();
		if (currentWeb != null)
		{
			try
			{
				SPView sPView = null;
				try
				{
					sPView = currentWeb.GetViewFromUrl(viewUrl);
				}
				catch (IndexOutOfRangeException)
				{
				}
				if (sPView == null)
				{
					list = GetSiteDirectoryList(currentWeb);
					if (list == null)
					{
						throw new LinksCheckerException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.Exception_SiteDirectoryUtil_cs0), new object[1] { viewUrl }));
					}
					sPView = list.DefaultView;
					if (sPView == null)
					{
						throw new LinksCheckerException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.Exception_SiteDirectoryUtil_cs1), new object[1] { viewUrl }));
					}
					ULS.SendTraceTag(926508408u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Verbose, "View not specified - using default view of SD list in web '{0}'", viewUrl);
				}
				else
				{
					list = sPView.ParentList;
					if (list == null)
					{
						throw new LinksCheckerException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.Exception_SiteDirectoryUtil_cs2), new object[1] { viewUrl }));
					}
				}
				return sPView;
			}
			catch
			{
				currentWeb.Close();
				currentWeb = null;
				sPSite.Close();
				sPSite = null;
				throw;
			}
		}
		throw new LinksCheckerException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.Exception_SiteDirectoryUtil_cs3), new object[1] { viewUrl }));
	}

	internal static string GetCaptureViewDisplayName(uint language)
	{
		return SPUtility.GetLocalizedString("$Resources:spscore,SitesList_CaptureViewName_Text;", null, language);
	}

	internal static void GetSiteDirectoryListInfo(string siteDirUrl, out string listName, out string captureViewName)
	{
		XmlNode xmlNode = null;
		XmlNode xmlNode2 = null;
		listName = null;
		captureViewName = null;
		using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
		{
			using Lists lists = new Lists();
			lists.Credentials = CredentialCache.DefaultCredentials;
			lists.Url = StringUtils.ConcatUrls(siteDirUrl, "_vti_bin/lists.asmx");
			xmlNode2 = lists.GetListCollection();
		}
		if (xmlNode2 == null)
		{
			ULS.SendTraceTag(959934827u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.High, "GetSiteDirectoryListInfo: Lists collection not found in site directory web: " + siteDirUrl);
			return;
		}
		string strB = 300.ToString(CultureInfo.InvariantCulture);
		XmlNodeList childNodes = xmlNode2.ChildNodes;
		foreach (XmlNode item in childNodes)
		{
			if (item.Attributes["ServerTemplate"] != null && string.Compare(item.Attributes["ServerTemplate"].Value, strB, StringComparison.OrdinalIgnoreCase) == 0)
			{
				if (item.Attributes["Title"] != null)
				{
					listName = item.Attributes["Title"].Value;
				}
				break;
			}
		}
		if (listName == null)
		{
			ULS.SendTraceTag(959934828u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.High, "GetSiteDirectoryListInfo: site dir list not found in site directory web: " + siteDirUrl);
			return;
		}
		using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
		{
			using Webs webs = new Webs();
			webs.Credentials = CredentialCache.DefaultCredentials;
			webs.Url = StringUtils.ConcatUrls(siteDirUrl, "_vti_bin/webs.asmx");
			xmlNode = webs.GetWeb(siteDirUrl);
		}
		if (xmlNode == null)
		{
			ULS.SendTraceTag(959934829u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.High, "GetSiteDirectoryListInfo: Site directory web not found: " + siteDirUrl);
			return;
		}
		if (xmlNode.Attributes["Language"] == null)
		{
			ULS.SendTraceTag(959934830u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.High, "GetSiteDirectoryListInfo: Language attribute not found in site directory: " + siteDirUrl);
			return;
		}
		string value = xmlNode.Attributes["Language"].Value;
		if (string.IsNullOrEmpty(value))
		{
			ULS.SendTraceTag(959934831u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.High, "GetSiteDirectoryListInfo: Language was not found for the site directory web: " + siteDirUrl);
			return;
		}
		uint num = Convert.ToUInt32(value, CultureInfo.InvariantCulture);
		captureViewName = GetCaptureViewDisplayName(num);
		if (string.IsNullOrEmpty(captureViewName))
		{
			ULS.SendTraceTag(959934832u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.High, "GetSiteDirectoryListInfo: Capture view not found in site directory: " + siteDirUrl);
		}
	}

	internal static string GetLocalSiteDirectoryLocation(SPWeb rootWeb)
	{
		if (rootWeb == null)
		{
			return string.Empty;
		}
		bool catchAccessDeniedException = SPSecurity.CatchAccessDeniedException;
		try
		{
			SPSecurity.CatchAccessDeniedException = false;
			if (!rootWeb.AllProperties.ContainsKey("DefaultSiteDirectorySiteId"))
			{
				return string.Empty;
			}
			string text = rootWeb.AllProperties["DefaultSiteDirectorySiteId"] as string;
			if (string.IsNullOrEmpty(text))
			{
				return string.Empty;
			}
			if (!rootWeb.AllProperties.ContainsKey("DefaultSiteDirectoryWebId"))
			{
				return string.Empty;
			}
			string text2 = rootWeb.AllProperties["DefaultSiteDirectoryWebId"] as string;
			if (string.IsNullOrEmpty(text2))
			{
				return string.Empty;
			}
			using SPSite sPSite = new SPSite(new Guid(text), rootWeb.Site.Zone);
			using SPWeb sPWeb = sPSite.OpenWeb(new Guid(text2));
			SPList siteDirectoryList = GetSiteDirectoryList(sPWeb);
			if (siteDirectoryList == null)
			{
				return string.Empty;
			}
			SPBasePermissions permissionMask = SPBasePermissions.ViewListItems | SPBasePermissions.AddListItems | SPBasePermissions.EditListItems;
			if (!siteDirectoryList.DoesUserHavePermissions(permissionMask))
			{
				return string.Empty;
			}
			return sPWeb.ServerRelativeUrl;
		}
		catch (FileNotFoundException)
		{
			return string.Empty;
		}
		catch (UnauthorizedAccessException)
		{
			return string.Empty;
		}
		finally
		{
			SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
		}
	}

	internal static void GetSiteDirectoryIds(string SiteDirectoryLoc, out Guid SiteId, out Guid WebId)
	{
		SiteId = Guid.Empty;
		WebId = Guid.Empty;
		if (string.IsNullOrEmpty(SiteDirectoryLoc))
		{
			return;
		}
		SPSite contextSite = SPControl.GetContextSite(HttpContext.Current);
		try
		{
			using SPWeb sPWeb = contextSite.OpenWeb(HttpEncodingUtility.UrlPathDecode(SiteDirectoryLoc));
			SiteId = contextSite.ID;
			WebId = sPWeb.ID;
		}
		catch (FileNotFoundException)
		{
		}
		catch (ArgumentException)
		{
		}
	}

	internal static string GetMasterSiteDirectoryLocation(PortalService PortalService)
	{
		if (PortalService == null)
		{
			return string.Empty;
		}
		if (string.IsNullOrEmpty(PortalService.MasterSiteDirectorySiteId))
		{
			return string.Empty;
		}
		string masterSiteDirectorySiteId = PortalService.MasterSiteDirectorySiteId;
		if (string.IsNullOrEmpty(masterSiteDirectorySiteId))
		{
			return string.Empty;
		}
		if (string.IsNullOrEmpty(PortalService.MasterSiteDirectoryWebId))
		{
			return string.Empty;
		}
		string masterSiteDirectoryWebId = PortalService.MasterSiteDirectoryWebId;
		if (string.IsNullOrEmpty(masterSiteDirectoryWebId))
		{
			return string.Empty;
		}
		try
		{
			SPSite contextSite = SPControl.GetContextSite(HttpContext.Current);
			using SPSite sPSite = new SPSite(new Guid(masterSiteDirectorySiteId), contextSite.Zone);
			using SPWeb sPWeb = sPSite.OpenWeb(new Guid(masterSiteDirectoryWebId));
			return sPWeb.Url;
		}
		catch (FileNotFoundException)
		{
			return string.Empty;
		}
	}

	internal static void GetCreateSiteLinkInformation(out string currentWebServerRelativeUrl, out bool allowSiteCollectionCreation, out bool enforceListingForSite, out SiteDirectoryEntryRequirements siteDirectoryEntryRequiements)
	{
		PortalSiteMapProvider webSiteMapProvider = PortalSiteMapProvider.WebSiteMapProvider;
		PortalWebSiteMapNode portalWebSiteMapNode = webSiteMapProvider.TryGetRootNode as PortalWebSiteMapNode;
		PortalWebSiteMapNode portalWebSiteMapNode2 = webSiteMapProvider.CurrentNode as PortalWebSiteMapNode;
		SPWeb sPWeb = null;
		bool flag = false;
		bool flag2 = false;
		SiteDirectoryEntryRequirements siteDirectoryEntryRequirements = SiteDirectoryEntryRequirements.AllSiteDirectoryCatMandatory;
		currentWebServerRelativeUrl = string.Empty;
		if (portalWebSiteMapNode != null && portalWebSiteMapNode2 != null)
		{
			object value = null;
			flag = portalWebSiteMapNode.TryGetProperty(LocalSiteDirectoryConstants.AllowSiteCollectionCreation.ToString(), out value) && Convert.ToBoolean(value, CultureInfo.InvariantCulture);
			object value2 = null;
			flag2 = portalWebSiteMapNode.TryGetProperty(LocalSiteDirectoryConstants.EnforceNewListingForSites.ToString(), out value2) && Convert.ToBoolean(value2, CultureInfo.InvariantCulture);
			object value3 = null;
			siteDirectoryEntryRequirements = (portalWebSiteMapNode.TryGetProperty(LocalSiteDirectoryConstants.SiteDirectoryEntryRequirements.ToString(), out value3) ? ConvertSiteDirectoryEntryRequirementFromStringToEnum(value3 as string) : SiteDirectoryEntryRequirements.AllSiteDirectoryCatMandatory);
			currentWebServerRelativeUrl = portalWebSiteMapNode2.ServerRelativeUrl;
		}
		else
		{
			SPSite contextSite = SPControl.GetContextSite(HttpContext.Current);
			if (contextSite != null)
			{
				sPWeb = contextSite.RootWeb;
			}
			if (sPWeb != null)
			{
				if (sPWeb.AllProperties.ContainsKey(LocalSiteDirectoryConstants.AllowSiteCollectionCreation.ToString()))
				{
					flag = Convert.ToBoolean(sPWeb.AllProperties[LocalSiteDirectoryConstants.AllowSiteCollectionCreation.ToString()], CultureInfo.InvariantCulture);
				}
				if (sPWeb.AllProperties.ContainsKey(LocalSiteDirectoryConstants.EnforceNewListingForSites.ToString()))
				{
					flag2 = Convert.ToBoolean(sPWeb.AllProperties[LocalSiteDirectoryConstants.EnforceNewListingForSites.ToString()], CultureInfo.InvariantCulture);
				}
				if (sPWeb.AllProperties.ContainsKey(LocalSiteDirectoryConstants.SiteDirectoryEntryRequirements.ToString()))
				{
					siteDirectoryEntryRequirements = ConvertSiteDirectoryEntryRequirementFromStringToEnum(sPWeb.AllProperties[LocalSiteDirectoryConstants.SiteDirectoryEntryRequirements.ToString()] as string);
				}
			}
			SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
			if (contextWeb == null)
			{
				currentWebServerRelativeUrl = contextWeb.ServerRelativeUrl;
			}
		}
		allowSiteCollectionCreation = flag;
		enforceListingForSite = flag2;
		siteDirectoryEntryRequiements = siteDirectoryEntryRequirements;
	}

	private static SiteDirectoryEntryRequirements ConvertSiteDirectoryEntryRequirementFromStringToEnum(string EntryRequirement)
	{
		if (string.IsNullOrEmpty(EntryRequirement))
		{
			return SiteDirectoryEntryRequirements.SiteDirectoryCatsOptional;
		}
		if (EntryRequirement.Equals(SiteDirectoryEntryRequirements.AllSiteDirectoryCatMandatory.ToString(), StringComparison.OrdinalIgnoreCase))
		{
			return SiteDirectoryEntryRequirements.AllSiteDirectoryCatMandatory;
		}
		if (EntryRequirement.Equals(SiteDirectoryEntryRequirements.OneSiteDirectoryCatMandatory.ToString(), StringComparison.OrdinalIgnoreCase))
		{
			return SiteDirectoryEntryRequirements.OneSiteDirectoryCatMandatory;
		}
		return SiteDirectoryEntryRequirements.SiteDirectoryCatsOptional;
	}
}
