using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Internal.CodeBehind;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Represents the page class used for all Publishing pages that use the page layout rendering model. </summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class TemplateRedirectionPage : PublishingCachablePage, IHttpHandler
{
	private class DummyPageHandlerFactory : PageHandlerFactory
	{
	}

	/// <summary>Specifies to store a string that contains the URL of the template page.</summary>
	public const string TemplatePageUrlToken = "~TemplatePageUrl";

	internal const string CustomMasterUrlToken = "~masterurl/custom.master";

	internal const string AppliedPageLayoutsAssociatedCtKey = "AppliedPageLayoutsAssociatedCt";

	private const string PageLayoutViewFields = "<FieldRef Name='PublishingAssociatedContentType'/><FieldRef Name='Title'/>";

	private string masterPageFile;

	private IHttpHandler handler;

	private string templateRedirectionUrl;

	private static Guid oobPackGuidStr = Guid.Empty;

	private static readonly Dictionary<SPContentTypeId, string> DefaultPageLayoutsAssociatedCt = new Dictionary<SPContentTypeId, string>
	{
		{
			SmallBusinessWebsiteContentTypeId.Page,
			"_catalogs/masterpage/SBFullPageLayout.aspx"
		},
		{
			SmallBusinessWebsiteContentTypeId.MultiAreaPage,
			"_catalogs/masterpage/SBTwoRowTwoColumnLayout.aspx"
		}
	};

	internal static SPContext CurrentContext
	{
		get
		{
			SPContext current = SPContext.Current;
			if (current == null)
			{
				SPException ex = new SPException(Resources.GetString("ErrorInvalidSPContextCurrent"));
				ULS.SendTraceTag(930046517u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "TemplateRedirectionPage.ComputeRedirectionVirtualPath(): Exception: SPContext.Current is null");
				throw ex;
			}
			return current;
		}
	}

	private string RedirectionUrl
	{
		get
		{
			if (templateRedirectionUrl == null)
			{
				templateRedirectionUrl = ComputeRedirectionVirtualPath(this);
			}
			return templateRedirectionUrl;
		}
	}

	public override string MasterPageFile
	{
		get
		{
			if (handler != null && masterPageFile == null && handler is Page page)
			{
				masterPageFile = page.MasterPageFile;
			}
			return masterPageFile;
		}
		set
		{
			masterPageFile = value;
		}
	}

	/// <summary>Gets a value that indicates if the page is reusable.</summary>
	/// <returns>false</returns>
	public new bool IsReusable => false;

	private static string GetPathFromUrlValue(SPFieldUrlValue urlValue, ICacheManager cm)
	{
		string text = null;
		if (!string.IsNullOrEmpty(urlValue.Url))
		{
			Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, object> masterPageGalleryCache = cm.MasterPageGalleryCache;
			object value2;
			string value = (string)(masterPageGalleryCache.TryGetValue("masterPageGalleryUrl", out value2) ? (value2 as string) : (masterPageGalleryCache["masterPageGalleryUrl"] = ((cm.ObjectFactory == null || cm.ObjectFactory.RootArea == null) ? CommonUtilities.ConcatUrls(SPContext.Current.Site.RootWeb.ServerRelativeUrl, "_catalogs/masterpage") : CommonUtilities.ConcatUrls(cm.ObjectFactory.RootArea.Url, "_catalogs/masterpage"))));
			Uri uri = new Uri(urlValue.Url);
			string text2 = Uri.UnescapeDataString(CommonUtilities.EnsureUrlStartsWithSlash(uri.LocalPath));
			if (text2.StartsWith(value, StringComparison.OrdinalIgnoreCase))
			{
				text = uri.LocalPath;
			}
		}
		if (string.IsNullOrEmpty(text))
		{
			ULS.SendTraceTag(930046516u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TemplateRedirectionPage.GetPathFromUrlValue(): Invalid page layout field value = '{0}'", (urlValue.Url != null) ? urlValue.Url : "null");
			throw new InvalidPageLayoutException(Resources.GetString("ErrorPageLayoutFieldInvalid"));
		}
		return text;
	}

	internal static string ComputeRedirectionVirtualPath(TemplateRedirectionPage basePage)
	{
		DisplayControlModes displayControlModes = PublishingCachablePage.DetermineDisplayControlModes();
		SPContext currentContext = CurrentContext;
		if (displayControlModes.displayMode == SPControlMode.Display && displayControlModes.controlMode == SPControlMode.Display)
		{
			currentContext.LoadContentTypes = false;
		}
		PublishingCachablePage.SetContextProperties();
		object objValue;
		SPFieldUrlValue sPFieldUrlValue = ((!SPContext.Current.GetValueFromPageData("PublishingPageLayout", out objValue)) ? new SPFieldUrlValue((string)currentContext.ListItem["PublishingPageLayout"]) : new SPFieldUrlValue((string)objValue));
		object objValue2 = null;
		if (SPContext.Current.GetValueFromPageData("BaseName", out objValue2))
		{
			SPContext.Current.ListItemDisplayName = objValue2.ToString();
		}
		else if (SPContext.Current.GetValueFromPageData("BaseName", out objValue2))
		{
			SPContext.Current.ListItemDisplayName = objValue2.ToString();
		}
		string text;
		if (PublishingPage.IsDisconnectedPublishingPageUrl(sPFieldUrlValue.Url))
		{
			text = sPFieldUrlValue.Url;
		}
		else
		{
			ICacheManager managerForContextSite = CacheManagerFactory.GetManagerForContextSite();
			text = GetPathFromUrlValue(sPFieldUrlValue, managerForContextSite);
		}
		if (currentContext.Site.IsSmallBusinessWebsite() && DesignPackageUtilities.IsAssetPartOfInstalledDesigns(text))
		{
			DesignPackageInfo packinfo = DesignPackageUtilities.GetCurrentlyAppliedPackage(currentContext.Site);
			if (!oobPackGuidStr.Equals(packinfo.PackageGuid))
			{
				bool flag = true;
				bool flag2 = true;
				if (ParseInstalledDesignFolderSubtree(text, out var packageGuid, out var _, out var minorVersion))
				{
					flag2 = packageGuid.Equals(packinfo.PackageGuid);
					flag = minorVersion == packinfo.MinorVersion;
				}
				if (!flag2 || !flag)
				{
					text = SwapPageLayoutForAssociatedContentType(currentContext, ref packinfo);
				}
			}
		}
		if (PublishingPage.IsDisconnectedPublishingPageUrl(text))
		{
			SPListItem listItem = SPContext.Current.ListItem;
			ULS.SendTraceTag(947549488u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TemplateRedirectionPage.CombineVirtualPaths(): Attempting to display a Page that is still disconnected: '{0}'", (listItem.Url != null) ? listItem.Url : "null");
			if (listItem.DoesUserHavePermissions(PageSettingsPage.RequiredRightsMask))
			{
				string linkUrl = SPUtility.GetWebLayoutsFolder(listItem.Web) + "PageSettings.aspx?Page=" + listItem.ID.ToString(CultureInfo.InvariantCulture);
				SPUtility.TransferToErrorPage(Resources.GetString("ErrorCannotDisplayPageWhenDisconnectedGoHereToFix"), Resources.GetString("ErrorCannotDisplayPageWhenDisconnectedGoHereToFixLinkText"), linkUrl);
			}
			SPUtility.TransferToErrorPage(Resources.GetString("ErrorCannotDisplayPageWhenDisconnected"));
		}
		if (basePage != null && !basePage.IsCallback && !basePage.IsPostBack)
		{
			PublishingHttpModule.MarkRequestForCaching();
		}
		return text;
	}

	private static string SwapPageLayoutForAssociatedContentType(SPContext context, ref DesignPackageInfo packinfo)
	{
		Dictionary<string, SPContentTypeId> dictionary = CurrentlyAppliedPageLayoutsAssociatedCt(context.Site, packinfo);
		SPListItem listItem = context.ListItem;
		PublishingPage publishingPage = new PublishingPage(listItem);
		string stringProperty = CommonUtilities.GetStringProperty(listItem.Properties, "PublishingPageLayoutName", string.Empty);
		SPContentTypeId id = publishingPage.ContentType.Parent.Id;
		string text;
		if (stringProperty != null && dictionary.ContainsKey(stringProperty) && dictionary[stringProperty] == id)
		{
			text = BuildPageLayoutUrl(context.Web, packinfo, stringProperty);
			ULS.SendTraceTag(1388827u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TemplateRedirectionPage.CombineVirtualPaths(): Attempting to redirect the page layout to the current package's page layout that has same name and content type: '{0}'", text);
		}
		else
		{
			text = TryMatchingRequestToPageLayout(context, packinfo, id, dictionary);
			ULS.SendTraceTag(1388828u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TemplateRedirectionPage.CombineVirtualPaths(): Attempting to redirect the page layout to the current package's page layout that has different name but same content type: '{0}'", text);
		}
		SavePageLayoutSettingForNextRequests(context, text);
		return text;
	}

	private static string TryMatchingRequestToPageLayout(SPContext context, DesignPackageInfo packinfo, SPContentTypeId associatedContentTypeId, Dictionary<string, SPContentTypeId> currentlyAppliedPageLayoutsCT)
	{
		string result = string.Empty;
		if (currentlyAppliedPageLayoutsCT.ContainsValue(associatedContentTypeId))
		{
			foreach (string key in currentlyAppliedPageLayoutsCT.Keys)
			{
				if (currentlyAppliedPageLayoutsCT[key] == associatedContentTypeId)
				{
					result = BuildPageLayoutUrl(context.Web, packinfo, key);
					break;
				}
			}
		}
		else
		{
			string oobPageLayoutByContentType = GetOobPageLayoutByContentType(associatedContentTypeId);
			if (!string.IsNullOrEmpty(oobPageLayoutByContentType))
			{
				result = oobPageLayoutByContentType;
			}
		}
		return result;
	}

	private static void SavePageLayoutSettingForNextRequests(SPContext context, string selectedPageLayoutUrl)
	{
		ULS.SendTraceTag(1388829u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TemplateRedirectionPage.CombineVirtualPaths(): Attempt to save selected page layout to Context.ListItem[PublishingPageLayout] for further requests: '{0}'", selectedPageLayoutUrl);
		CommonUtilities.RunWithElevatedSiteAndWebEx(context.Site, context.Site.RootWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate
		{
			PublishingPage currentPage = PublishingPage.GetPublishingPage(context.ListItem);
			currentPage.ListItem[FieldId.PageLayout] = new SPFieldUrlValue(selectedPageLayoutUrl);
			try
			{
				CmsSecurityUtilities.RunWithAllowUnsafeUpdates(currentPage.PublishingWeb.Web, delegate
				{
					using (EventReceiverUtility.GetDisabledEventFiringScope())
					{
						currentPage.ListItem.SystemUpdate(incrementListItemVersion: false);
					}
				});
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1680329u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TemplateRedirectionPage.CombineVirtualPaths(): Error encountered when trying to save selected page layout. Exception message: '{0}'", ex.Message);
			}
		});
	}

	private static string BuildPageLayoutUrl(SPWeb web, DesignPackageInfo packInfo, string pageLayoutName)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0}/{1}", new object[2]
		{
			DesignPackageUtilities.GetMasterPageGalleryPackageFolder(web, packInfo).ServerRelativeUrl,
			pageLayoutName
		});
	}

	private static bool ParseInstalledDesignFolderSubtree(string url, out Guid packageGuid, out int majorVersion, out int minorVersion)
	{
		bool flag = false;
		packageGuid = Guid.Empty;
		majorVersion = (minorVersion = 0);
		bool result = false;
		int num = url.IndexOf("Installed Designs", 0, StringComparison.OrdinalIgnoreCase);
		if (num < 0)
		{
			return false;
		}
		string text = url.Substring(checked(num + "Installed Designs".Length + 1));
		string[] array = text.Split(new string[1] { "/" }, StringSplitOptions.RemoveEmptyEntries);
		if (array.Length > 1)
		{
			if (!Guid.TryParse(array[0], out packageGuid))
			{
				return false;
			}
			if (!string.IsNullOrWhiteSpace(array[1]))
			{
				string[] array2 = array[1].Replace("v", "").Split(new string[1] { "." }, StringSplitOptions.None);
				if (array2.Length > 1 && int.TryParse(array2[0], out majorVersion) && int.TryParse(array2[1], out minorVersion))
				{
					result = majorVersion > 0;
				}
			}
		}
		return result;
	}

	/// <summary>Transfers execution to the page layout.</summary>
	/// <param name="context">An HttpContext object that represents the HTTP-specific information of the process request.</param>
	public new void ProcessRequest(HttpContext context)
	{
		SPUserEngagement.WriteLog("RenderPagePortalPublishing");
		try
		{
			IHttpHandlerFactory httpHandlerFactory = new DummyPageHandlerFactory();
			handler = httpHandlerFactory.GetHandler(null, null, RedirectionUrl, null);
			handler.ProcessRequest(context);
			handler = null;
		}
		catch (ThreadAbortException ex)
		{
			string stackTrace = ex.StackTrace;
			ULS.SendTraceTag(929460086u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Caught a thread abort exception in TemplateRedirectionPage.ProcessRequest, the exception may be expected. stack trace={0}", stackTrace);
			throw;
		}
	}

	private static string GetOobPageLayoutByContentType(SPContentTypeId associatedContentTypeId)
	{
		if (DefaultPageLayoutsAssociatedCt.ContainsKey(associatedContentTypeId))
		{
			return DefaultPageLayoutsAssociatedCt[associatedContentTypeId];
		}
		return null;
	}

	private static Dictionary<string, SPContentTypeId> CurrentlyAppliedPageLayoutsAssociatedCt(SPSite site, DesignPackageInfo packInfo)
	{
		if (DesignPackageUtilities.GetItemFromPropertyBag(site, "AppliedPageLayoutsAssociatedCt") is Dictionary<string, SPContentTypeId> result)
		{
			return result;
		}
		Dictionary<string, SPContentTypeId> dictionary = new Dictionary<string, SPContentTypeId>();
		SPFolder masterPageGalleryPackageFolder = DesignPackageUtilities.GetMasterPageGalleryPackageFolder(site.RootWeb, packInfo);
		IEnumerable<PageLayout> pageLayoutsInPackagingFolder = GetPageLayoutsInPackagingFolder(site, masterPageGalleryPackageFolder);
		foreach (PageLayout item in pageLayoutsInPackagingFolder)
		{
			dictionary.Add(item.Name, item.AssociatedContentTypeId);
		}
		DesignPackageUtilities.SetItemFromPropertyBag(site, "AppliedPageLayoutsAssociatedCt", dictionary);
		return dictionary;
	}

	private static IEnumerable<PageLayout> GetPageLayoutsInPackagingFolder(SPSite site, SPFolder masterPageGalleryPackageFolder)
	{
		PublishingSite publishingSite = new PublishingSite(site);
		SPContentType sPContentType = CommonUtilities.FindContentTypeOnList(publishingSite.LayoutsDocumentLibrary.ContentTypes, ContentTypeId.PageLayout);
		StringBuilder stringBuilder = new StringBuilder("<Where><And>");
		QueryBuilderHelper.AddToQuery(stringBuilder, excludeObsolete: true, sPContentType.Id.ToString());
		QueryBuilderHelper.AddMatchFileExtensionToQuery(stringBuilder, "aspx");
		stringBuilder.Append("</And></Where>");
		SPQuery sPQuery = new SPQuery();
		sPQuery.ViewAttributes = "Scope=\"Recursive\"";
		sPQuery.RowLimit = 0u;
		sPQuery.Folder = masterPageGalleryPackageFolder;
		sPQuery.Query = stringBuilder.ToString();
		sPQuery.ViewFields = "<FieldRef Name='PublishingAssociatedContentType'/><FieldRef Name='Title'/>";
		return new PageLayoutCollection(publishingSite.LayoutsDocumentLibrary, sPQuery);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.TemplateRedirectionPage" /> object.</summary>
	public TemplateRedirectionPage()
	{
	}
}
