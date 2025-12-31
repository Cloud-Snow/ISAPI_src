using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.DirectoryServices;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net.Mail;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.Serialization.Json;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web;
using System.Web.UI;
using System.Web.UI.Design;
using System.Web.UI.WebControls;
using System.Xml;
using System.Xml.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing;

internal static class CommonUtilities
{
	internal delegate void ElevatedSiteAndWebProcessor(SPSite siteElev, SPWeb webElev, bool isNewUserToken);

	internal delegate void ElevatedSiteProcessor(SPSite siteElev);

	internal delegate void PublishedFileProcessor(SPListItem item, SPFile file, SPFileVersion publishedVersion);

	internal delegate bool IsItemOnHoldDelegate(SPListItem item);

	internal delegate object SPListItemActionDelegate(SPListItem item, object additionalData);

	internal const string IsPublishingCatalogPropertyKey = "IsPublishingCatalog";

	internal const string PublishingCatalogSettingsPropertyKey = "PublishingCatalogSettings";

	internal const string WebRelativeUrlPrefix = "~site/";

	internal const string SiteRelativeUrlPrefix = "~sitecollection/";

	internal const string WebLanguageUrlToken = "~language";

	internal const uint MaxUrlPathLength = 2047u;

	internal const int MaxFileNameLength = 128;

	internal const int MaxSubWebsWithSameBaseName = 100;

	internal const string RouteQueryKey = "route";

	internal const string RouteQueryValue = "1";

	internal const string UrlPathSeparatorString = "/";

	private const string DefaultEmailContentType = "text/plain";

	internal const string HtmlEmailContentType = "text/html";

	internal const string ListHasIPRFieldsProperty = "ecm_ListFieldsReadyForIPR";

	internal static string UsageEventUrlHttpContextKey = "UsageEventUrl";

	internal static string UsageEventSiteHttpContextKey = "UsageEventSite";

	internal static string UsageEventWebHttpContextKey = "UsageEventWeb";

	internal static string NewlyCreatedChannelsKey = "NewlyCreatedChannels";

	internal static string NewlyDeletedChannelsKey = "NewlyDeletedChannels";

	internal static readonly Guid MdsFeatureId = new Guid("87294C72-F260-42f3-A41B-981A2FFCE37A");

	internal static readonly SPBasePermissions DesignerRequiredRightsMask = SPBasePermissions.ViewListItems | SPBasePermissions.OpenItems | SPBasePermissions.ViewFormPages | SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.AddAndCustomizePages | SPBasePermissions.ApplyThemeAndBorder | SPBasePermissions.ApplyStyleSheets;

	private static readonly Regex IsLayoutsUrlRegex = new Regex("(^|/)_layouts/", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);

	private static IsItemOnHoldDelegate commonOnHoldCallback;

	internal static char objectDelimiter = ';';

	internal static char objectPropertyDelimiter = ',';

	internal static IsItemOnHoldDelegate IsItemOnHoldCallback
	{
		get
		{
			return commonOnHoldCallback;
		}
		set
		{
			commonOnHoldCallback = value;
		}
	}

	internal static bool IsAccessibilityModeEnabled
	{
		get
		{
			HttpCookie httpCookie = HttpContext.Current.Request.Cookies["WSS_AccessibilityFeature"];
			if (httpCookie != null)
			{
				return httpCookie.Value == "true";
			}
			return false;
		}
	}

	public static Uri CurrentUri => CommonUtility.CurrentUri;

	internal static bool IsLayoutsUrl(string url)
	{
		return IsLayoutsUrlRegex.IsMatch(url);
	}

	internal static bool IsValidWelcomePageUrl(string pageUrl)
	{
		if (string.IsNullOrEmpty(pageUrl))
		{
			return false;
		}
		if (Uri.TryCreate(pageUrl, UriKind.Absolute, out var _))
		{
			return !pageUrl.StartsWith("/", StringComparison.OrdinalIgnoreCase);
		}
		return true;
	}

	internal static void EnableMds(SPWeb web)
	{
		if (web.Features[MdsFeatureId] == null)
		{
			web.Features.Add(MdsFeatureId);
		}
	}

	internal static void DisableMds(SPWeb web)
	{
		if (web.Features[MdsFeatureId] != null)
		{
			web.Features.Remove(MdsFeatureId);
		}
	}

	public static bool IsMdsEnabled(SPWeb web)
	{
		return web.Features[MdsFeatureId] != null;
	}

	internal static void ConfirmNotNull(object value, string parameterName)
	{
		if (value == null)
		{
			throw new ArgumentNullException(parameterName);
		}
	}

	internal static void ConfirmNotNullOrEmpty(string value, string parameterName)
	{
		if (string.IsNullOrEmpty(value))
		{
			throw new ArgumentNullException(parameterName);
		}
	}

	internal static void ConfirmNotNullOrEmptyString(string value, string parameterName)
	{
		if (string.IsNullOrEmpty(value))
		{
			throw new ArgumentException(Resources.GetString("ErrorEmptyStringValue"), parameterName);
		}
	}

	internal static void ConfirmNotCentralAdminWebApp(SPWeb web)
	{
		ConfirmNotNull(web, "web");
		if (web.Site.WebApplication is SPAdministrationWebApplication)
		{
			ULS.SendTraceTag(913799481u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "CommonUtilities.ConfirmNotCentralAdminWebApp(): Failed trying to activate publishing sites/features on CentralAdmin Web App. WebUrl: '{0}' ", web.Url);
			throw new SPException(Resources.GetFormattedString("ErrorPublishingFeaturesDisallowedInCentralAdminWebApplication", web.Url));
		}
	}

	internal static void ConfirmNotAppWeb(SPWeb web)
	{
		ConfirmNotNull(web, "web");
		if (web.IsAppWeb)
		{
			ULS.SendTraceTag(2204433u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "CommonUtilities.ConfirmNotAppWeb(): Failed trying to activate publishing sites/features on Application. WebUrl: '{0}' ", web.Url);
			throw new SPException(Resources.GetFormattedString("ErrorPublishingFeaturesDisallowedInAppWeb", web.Url));
		}
	}

	internal static XmlNode FindChildXmlNodeByName(XmlNode parentNode, string nodeName)
	{
		XmlNode xmlNode = parentNode.FirstChild;
		XmlNode xmlNode2 = null;
		while (xmlNode != null && xmlNode2 == null)
		{
			if (string.Compare(xmlNode.LocalName, nodeName, StringComparison.OrdinalIgnoreCase) == 0)
			{
				xmlNode2 = xmlNode;
			}
			xmlNode = xmlNode.NextSibling;
		}
		return xmlNode2;
	}

	internal static bool GetBooleanProperty(Hashtable properties, string propertyName, bool defaultValue)
	{
		if (!properties.ContainsKey(propertyName))
		{
			return defaultValue;
		}
		bool flag = defaultValue;
		try
		{
			return Convert.ToBoolean(properties[propertyName], CultureInfo.InvariantCulture);
		}
		catch (InvalidCastException)
		{
			return defaultValue;
		}
	}

	internal static int GetIntProperty(Hashtable properties, string propName, int defaultValue)
	{
		if (!properties.ContainsKey(propName))
		{
			return defaultValue;
		}
		int num = defaultValue;
		try
		{
			return Convert.ToInt32(properties[propName], CultureInfo.InvariantCulture);
		}
		catch (InvalidCastException)
		{
			return defaultValue;
		}
	}

	internal static long GetLongProperty(Hashtable properties, string propName, long defaultValue)
	{
		if (!properties.ContainsKey(propName))
		{
			return defaultValue;
		}
		long num = defaultValue;
		try
		{
			return Convert.ToInt64(properties[propName], CultureInfo.InvariantCulture);
		}
		catch (InvalidCastException)
		{
			return defaultValue;
		}
	}

	internal static string GetStringProperty(Hashtable properties, string propName, string defaultValue)
	{
		if (!properties.ContainsKey(propName))
		{
			return defaultValue;
		}
		return properties[propName].ToString();
	}

	internal static Guid GetGuidProperty(Hashtable properties, string propName, Guid defaultValue)
	{
		if (!properties.ContainsKey(propName))
		{
			return defaultValue;
		}
		string text = properties[propName].ToString();
		if (string.IsNullOrEmpty(text))
		{
			return defaultValue;
		}
		Guid guid = defaultValue;
		try
		{
			return new Guid(text);
		}
		catch (FormatException)
		{
			return defaultValue;
		}
	}

	internal static bool GetBoolIprProperty(SPList list, string propName)
	{
		return GetBoolIprPropertyCore(list, propName) == true;
	}

	internal static bool? GetBoolIprPropertyCore(SPList list, string propName)
	{
		bool? result = null;
		if (list != null && list.RootFolder != null && list.RootFolder.Properties != null)
		{
			Hashtable properties = list.RootFolder.Properties;
			object obj = properties[propName];
			if (obj != null)
			{
				result = obj.ToString().Equals(bool.TrueString, StringComparison.OrdinalIgnoreCase);
			}
		}
		return result;
	}

	internal static void SetBooleanProperty(Hashtable properties, string propName, bool newValue)
	{
		properties[propName] = newValue.ToString();
	}

	internal static void SetIntProperty(Hashtable properties, string propName, int newValue)
	{
		properties[propName] = newValue;
	}

	internal static void SetLongProperty(Hashtable properties, string propName, long newValue)
	{
		properties[propName] = newValue.ToString(CultureInfo.InvariantCulture);
	}

	internal static void SetStringProperty(Hashtable properties, string propName, string newValue)
	{
		properties[propName] = newValue;
	}

	internal static void SetGuidProperty(Hashtable properties, string propName, Guid newValue)
	{
		properties[propName] = newValue.ToString();
	}

	internal static SPDocumentLibrary GetDocLibByUrl(SPWeb web, string webRelativeUrl)
	{
		SPList sPList = null;
		string strUrl = SPUrlUtility.CombineUrl(web.ServerRelativeUrl, webRelativeUrl);
		try
		{
			sPList = web.GetList(strUrl);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(913799521u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "CommonUtilities.GetDocLibByUrl(): Retrieving specified doclib threw exception: {0}", ex.ToString());
		}
		catch (ArgumentException ex2)
		{
			ULS.SendTraceTag(1920039022u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "CommonUtilities.GetDocLibByUrl(): Retrieving doclib {0} threw argument exception: {1}", webRelativeUrl, ex2.ToString());
		}
		catch (FileNotFoundException ex3)
		{
			ULS.SendTraceTag(2183939u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "CommonUtilities.GetDocLibByUrl(): Retrieving doclib {0} threw exception: {1}", webRelativeUrl, ex3.ToString());
		}
		return sPList as SPDocumentLibrary;
	}

	internal static bool GetFileNameWithOutExtension(string fileNameWithExtension, IEnumerable<string> validExtensions, out string fileNameWithoutExtension)
	{
		fileNameWithoutExtension = fileNameWithExtension;
		int num = fileNameWithExtension.LastIndexOf(".", StringComparison.Ordinal);
		if (num >= 0)
		{
			string strA = fileNameWithExtension.Substring(num, checked(fileNameWithExtension.Length - num));
			foreach (string validExtension in validExtensions)
			{
				if (string.Compare(strA, validExtension, StringComparison.OrdinalIgnoreCase) == 0)
				{
					fileNameWithoutExtension = fileNameWithExtension.Substring(0, num);
					return true;
				}
			}
		}
		return false;
	}

	internal static bool GetFileNameWithOutExtension(string fileNameWithExtension, string validExtension, out string fileNameWithoutExtension)
	{
		return GetFileNameWithOutExtension(fileNameWithExtension, new string[1] { validExtension }, out fileNameWithoutExtension);
	}

	internal static string GetFileNameWithOutExtension(string fileNameWithExtension)
	{
		if (string.IsNullOrEmpty(fileNameWithExtension))
		{
			return fileNameWithExtension;
		}
		int num = fileNameWithExtension.LastIndexOf('.');
		if (num >= 0)
		{
			return fileNameWithExtension.Substring(0, num);
		}
		return fileNameWithExtension;
	}

	internal static string ConvertToAbsoluteUrl(string siteCollectionRelativeUrl, SPSite site)
	{
		string result = null;
		string url = site.Url;
		url = EnsureEndsWithPathSeparator(url);
		Uri baseUri = new Uri(url);
		Uri uri = new Uri(baseUri, siteCollectionRelativeUrl);
		if (uri.IsAbsoluteUri)
		{
			result = uri.AbsoluteUri;
			result = Uri.UnescapeDataString(result);
		}
		return result;
	}

	internal static string ConvertToAbsoluteUrl(string siteCollectionRelativeUrl, string siteUrl)
	{
		string result = null;
		siteUrl = EnsureEndsWithPathSeparator(siteUrl);
		Uri baseUri = new Uri(siteUrl);
		Uri uri = new Uri(baseUri, siteCollectionRelativeUrl);
		if (uri.IsAbsoluteUri)
		{
			result = uri.AbsoluteUri;
			result = Uri.UnescapeDataString(result);
		}
		return result;
	}

	internal static string EnsureEndsWithPathSeparator(string url)
	{
		ConfirmNotNull(url, "url");
		if (url.EndsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			return url;
		}
		return url + "/";
	}

	internal static string ConcatFileSystemPaths(string firstPart, string secondPart)
	{
		return ConcatUrlsOrFileSystemPaths(firstPart, secondPart, Path.DirectorySeparatorChar.ToString());
	}

	internal static string ConcatUrls(params string[] parts)
	{
		if (parts == null || parts.Length == 0)
		{
			return string.Empty;
		}
		string text = parts[0];
		for (int i = 1; i < parts.Length; i = checked(i + 1))
		{
			text = ConcatUrlsOrFileSystemPaths(text, parts[i], "/");
		}
		return text;
	}

	internal static string ConcatUrls(string firstPart, string secondPart)
	{
		return ConcatUrlsOrFileSystemPaths(firstPart, secondPart, "/");
	}

	private static string ConcatUrlsOrFileSystemPaths(string firstPart, string secondPart, string separatorString)
	{
		if (firstPart.EndsWith(separatorString, StringComparison.OrdinalIgnoreCase))
		{
			if (secondPart.StartsWith(separatorString, StringComparison.OrdinalIgnoreCase))
			{
				firstPart = firstPart.TrimEnd(separatorString.ToCharArray());
			}
			return firstPart + secondPart;
		}
		if (secondPart.StartsWith(separatorString, StringComparison.OrdinalIgnoreCase))
		{
			return firstPart + secondPart;
		}
		return firstPart + separatorString + secondPart;
	}

	internal static string GetSiteRelativeUrlByTrimmingSiteToken(string url)
	{
		string text = ConcatUrls("~sitecollection/", string.Empty);
		if (url != null && url.StartsWith(text, StringComparison.OrdinalIgnoreCase))
		{
			url = url.Substring(text.Length);
		}
		return url;
	}

	internal static bool AreRelativeUrlsEqual(string firstPart, string secondPart)
	{
		if (!firstPart.StartsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			firstPart = "/" + firstPart;
		}
		if (!secondPart.StartsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			secondPart = "/" + secondPart;
		}
		return firstPart.ToUpperInvariant() == secondPart.ToUpperInvariant();
	}

	internal static string ReplaceFileNameInUrl(string oldUrl, string newFileName)
	{
		if (!oldUrl.Contains("/"))
		{
			return newFileName;
		}
		return ConcatUrls(oldUrl.Substring(0, checked(oldUrl.LastIndexOf('/') + 1)), newFileName);
	}

	internal static string RemoveListNameFromItemUrl(string itemUrl)
	{
		string result = itemUrl;
		if (itemUrl.StartsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			ULS.SendTraceTag(1422164u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "RemoveListNameFromItemUrl called with a server-relative URL {0}", itemUrl);
			itemUrl = itemUrl.Substring(1);
		}
		if (itemUrl.Contains("/"))
		{
			result = itemUrl.Substring(itemUrl.IndexOf('/'));
		}
		else
		{
			ULS.SendTraceTag(1422165u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "RemoveListNameFromItemUrl: can't find separator for list on url {0}", itemUrl);
		}
		return result;
	}

	internal static string GetUrlLink(string siteUrl, string urlAltText)
	{
		return string.Format(CultureInfo.InvariantCulture, "<a href=\"{0}\" alt=\"{1}\">{2}</a>", new object[3]
		{
			SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.NoEncode(siteUrl)),
			HttpEncodingUtility.HtmlAttributeEncode(urlAltText),
			SPHttpUtility.HtmlEncode(siteUrl)
		});
	}

	internal static string GetUrlDisplayLink(string siteUrl, string displayText)
	{
		return string.Format(CultureInfo.InvariantCulture, "<a href=\"{0}\">{1}</a>", new object[2]
		{
			SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.NoEncode(siteUrl)),
			SPHttpUtility.HtmlEncode(displayText)
		});
	}

	internal static string GetUniqueFileName(SPWeb parentWeb, string targetFolderUrl, string baseNameNoExtension, string extension, bool removeInvalidUrlChars)
	{
		if (baseNameNoExtension.EndsWith(extension, StringComparison.OrdinalIgnoreCase))
		{
			baseNameNoExtension = baseNameNoExtension.Remove(checked(baseNameNoExtension.Length - extension.Length));
		}
		if (removeInvalidUrlChars)
		{
			baseNameNoExtension = ConvertToValidUrlFileName(baseNameNoExtension);
		}
		string text = null;
		if (baseNameNoExtension.Length > PublishingPage.MaximumPageNameLength)
		{
			baseNameNoExtension = baseNameNoExtension.Substring(0, PublishingPage.MaximumPageNameLength);
		}
		string text2 = baseNameNoExtension + extension;
		if (!DoesFileExistInDocLibFolder(parentWeb, text2, targetFolderUrl))
		{
			text = text2;
		}
		if (string.IsNullOrEmpty(text))
		{
			do
			{
				if (baseNameNoExtension.Length > PublishingPage.MaximumPageNameTokenLength)
				{
					baseNameNoExtension = baseNameNoExtension.Substring(0, PublishingPage.MaximumPageNameTokenLength);
				}
				DateTime dateTime = GetContextRegionalSettings(parentWeb).TimeZone.UTCToLocalTime(DateTime.UtcNow);
				text = baseNameNoExtension + dateTime.ToString("MMdd-", CultureInfo.InvariantCulture) + (dateTime.Ticks % 9999).ToString(CultureInfo.InvariantCulture) + extension;
			}
			while (DoesFileExistInDocLibFolder(parentWeb, text, targetFolderUrl));
		}
		return text;
	}

	internal static string GetFolderNameForUser(SPUser user)
	{
		string text = null;
		string domainName = null;
		string userName = null;
		string windowsUsername = GetWindowsUsername(user);
		SplitDomainUserNames(windowsUsername, out domainName, out userName);
		if (!string.IsNullOrEmpty(userName))
		{
			text = (string.IsNullOrEmpty(domainName) ? userName : (domainName + "_" + userName));
		}
		text = text?.Replace('.', '_');
		if (text == null || text.Length > 128 || !SPUrlUtility.IsLegalFileName(text))
		{
			text = user.ID.ToString("D", CultureInfo.InvariantCulture);
		}
		return text;
	}

	private static string GetWindowsUsername(SPUser user)
	{
		string result = null;
		string loginName = user.LoginName;
		checked
		{
			if (SPClaimProviderManager.IsEncodedClaim(loginName))
			{
				SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(loginName);
				SPOriginalIssuerType issuerType = SPOriginalIssuers.GetIssuerType(sPClaim.OriginalIssuer);
				result = ((issuerType != SPOriginalIssuerType.Windows) ? sPClaim.Value : EnsureWindowsLegacyAndClaimsEquivalence(loginName));
			}
			else
			{
				int num = loginName.IndexOf('\\');
				if (num >= 0)
				{
					result = loginName;
				}
				num = loginName.IndexOf('@');
				if (num >= 0)
				{
					result = loginName.Substring(num + 1) + "\\" + loginName.Substring(0, num);
				}
				num = loginName.IndexOf(':');
				if (num >= 0)
				{
					result = loginName.Substring(0, num) + "\\" + loginName.Substring(num + 1);
				}
			}
			return result;
		}
	}

	private static string EnsureWindowsLegacyAndClaimsEquivalence(string accountName)
	{
		if (SPClaimProviderManager.IsEncodedClaim(accountName))
		{
			SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(accountName);
			SPOriginalIssuerType issuerType = SPOriginalIssuers.GetIssuerType(sPClaim.OriginalIssuer);
			if (issuerType == SPOriginalIssuerType.Windows)
			{
				try
				{
					NTAccount nTAccountFromClaim = SPActiveDirectoryClaimProvider.GetNTAccountFromClaim(sPClaim);
					if (nTAccountFromClaim != null)
					{
						return nTAccountFromClaim.Value;
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(2367708u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CommonUtilities.EnsureWindowsLegacyAndClaimsEquivalence: Could not get NTAccount for Windows Claim (Account: {0}, Exception: {1})", accountName, ex);
					if (IsFatalException(ex))
					{
						throw;
					}
				}
			}
		}
		return accountName;
	}

	internal static bool DoesFileExistInDocLibRootFolder(SPDocumentLibrary documentLibrary, string fileName)
	{
		return DoesFileExistInDocLibFolder(documentLibrary.ParentWeb, fileName, documentLibrary.RootFolder.ServerRelativeUrl);
	}

	internal static bool DoesFileExistInDocLibFolder(SPWeb parentWeb, string fileName, string folderUrl)
	{
		string strUrl = ConcatUrls(folderUrl, fileName);
		try
		{
			SPFile file = parentWeb.GetFile(strUrl);
			return file.Exists;
		}
		catch (SPException)
		{
		}
		catch (FileNotFoundException)
		{
		}
		catch (ArgumentException)
		{
		}
		return false;
	}

	internal static SPFile GetFileFromUrl(string url, SPSite site)
	{
		string url2 = ConvertToAbsoluteUrl(url, site);
		SPWeb sPWeb = site.OpenWeb();
		SPFile fileFromUrl = GetFileFromUrl(url2, sPWeb);
		if (fileFromUrl == null)
		{
			sPWeb?.Close();
		}
		return fileFromUrl;
	}

	internal static SPFile GetFileFromUrl(string url, SPWeb web)
	{
		ConfirmNotNullOrEmpty(url, "url");
		ConfirmNotNull(web, "web");
		SPFile sPFile = null;
		try
		{
			object fileOrFolderObject = web.GetFileOrFolderObject(url);
			return fileOrFolderObject as SPFile;
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(913799522u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "GetFileFromUrl: SPException when attempting get file Url {0} {1} {2}", url, ex.Message, ex.StackTrace);
			throw;
		}
		catch (FileNotFoundException ex2)
		{
			ULS.SendTraceTag(913799523u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "GetFileFromUrl: FileNotFoundException when attempting get file Url {0} {1} {2}", url, ex2.Message, ex2.StackTrace);
			throw;
		}
		catch (ArgumentException ex3)
		{
			ULS.SendTraceTag(913799524u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "GetFileFromUrl: ArgumentException when attempting get file Url {0} {1} {2}", url, ex3.Message, ex3.StackTrace);
			throw;
		}
		catch (PathTooLongException ex4)
		{
			ULS.SendTraceTag(913799525u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "GetFileFromUrl: PathTooLongException when attempting get file Url {0} {1} {2}", url, ex4.Message, ex4.StackTrace);
			throw;
		}
	}

	internal static SPFile TryGetFileFromUrl(string url, SPWeb web)
	{
		if (string.IsNullOrEmpty(url) || web == null)
		{
			return null;
		}
		SPFile sPFile = null;
		try
		{
			sPFile = GetFileFromUrl(url, web);
			if (!sPFile.Exists)
			{
				ULS.SendTraceTag(930036074u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetFileFromUrl: File did not exist when attempting get file Url {0} ", url);
				sPFile = null;
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(930036075u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetFileFromUrl: SPException when attempting get file Url {0} {1} {2}", url, ex.Message, ex.StackTrace);
		}
		catch (FileNotFoundException ex2)
		{
			ULS.SendTraceTag(930036076u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetFileFromUrl: FileNotFoundException when attempting get file Url {0} {1} {2}", url, ex2.Message, ex2.StackTrace);
		}
		catch (ArgumentException ex3)
		{
			ULS.SendTraceTag(930036077u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetFileFromUrl: ArgumentException when attempting get file Url {0} {1} {2}", url, ex3.Message, ex3.StackTrace);
		}
		catch (PathTooLongException ex4)
		{
			ULS.SendTraceTag(930036078u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetFileFromUrl: PathTooLongException when attempting get file Url {0} {1} {2}", url, ex4.Message, ex4.StackTrace);
		}
		return sPFile;
	}

	internal static SPListItem TryGetItemFromUrl(SPWeb web, string serverRelUrl, string[] fields)
	{
		ConfirmNotNullOrEmptyString(serverRelUrl, "serverrelUrl");
		ConfirmNotNull(web, "web");
		SPListItem result = null;
		try
		{
			result = ((fields != null && fields.Length > 0) ? web.GetListItemFields(serverRelUrl, fields) : web.GetListItem(serverRelUrl));
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(73883u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetItemFromUrl: SPException when attempting get item Url {0} {1} {2}", serverRelUrl, ex.Message, ex.StackTrace);
		}
		catch (FileNotFoundException ex2)
		{
			ULS.SendTraceTag(73884u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetItemFromUrl: FileNotFoundException when attempting get item Url {0} {1} {2}", serverRelUrl, ex2.Message, ex2.StackTrace);
		}
		catch (ArgumentException ex3)
		{
			ULS.SendTraceTag(73885u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetItemFromUrl: ArgumentException when attempting get item Url {0} {1} {2}", serverRelUrl, ex3.Message, ex3.StackTrace);
		}
		catch (PathTooLongException ex4)
		{
			ULS.SendTraceTag(73886u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetItemFromUrl: PathTooLongException when attempting get item Url {0}: {1} {2}", serverRelUrl, ex4.Message, ex4.StackTrace);
		}
		return result;
	}

	internal static ObjectSerializer GetObjectSerializerFromUrlSwallowExceptions(string url, SPWeb web)
	{
		ObjectSerializer result = null;
		object obj = null;
		if (string.IsNullOrEmpty(url) || web == null)
		{
			return null;
		}
		try
		{
			obj = web.GetObject(url);
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(913799531u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "GetObjectSerializerFromUrlSwallowEx: ArgumentException when attempting get object from Url {0} {1} {2}", url, ex.Message, ex.StackTrace);
			return null;
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(913799532u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "GetObjectSerializerFromUrlSwallowEx: SPException when attempting get object from Url {0} {1} {2}", url, ex2.Message, ex2.StackTrace);
			return null;
		}
		if (obj.GetType().Name.Equals(typeof(SPFile).Name))
		{
			SPFile sPFile = (SPFile)obj;
			if (sPFile != null)
			{
				result = ObjectSerializer.GetObjectSerializer(sPFile);
			}
		}
		else if (obj.GetType().Name.Equals(typeof(SPListItem).Name))
		{
			SPListItem sPListItem = (SPListItem)obj;
			if (sPListItem != null)
			{
				result = ObjectSerializer.GetObjectSerializer(sPListItem);
			}
		}
		else if (obj.GetType().Name.Equals(typeof(SPFolder).Name))
		{
			SPFolder sPFolder = (SPFolder)obj;
			if (sPFolder != null && sPFolder.Exists)
			{
				result = ObjectSerializer.GetObjectSerializer(sPFolder);
			}
		}
		return result;
	}

	internal static bool TryGetListByUrl(SPWeb web, string listUrlName, out SPList list)
	{
		ConfirmNotNull(web, "web");
		ConfirmNotNullOrEmptyString(listUrlName, "listUrlName");
		bool result = false;
		try
		{
			list = Store.GetListByUrl(web, listUrlName);
			if (list != null)
			{
				result = true;
			}
			else
			{
				ULS.SendTraceTag(1702130744u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "TryGetListByUrl: Received null instead of exception or a valid list object when trying to get list with url '{0}' from web {1}", listUrlName, web.Url);
			}
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(930036079u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetListByUrl: ArgumentException when attempting get list from Url {0} {1} {2}", listUrlName, ex.Message, ex.StackTrace);
			list = null;
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(930036080u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetListByUrl: SPException when attempting get list from Url {0} {1} {2}", listUrlName, ex2.Message, ex2.StackTrace);
			list = null;
		}
		catch (FileNotFoundException ex3)
		{
			ULS.SendTraceTag(930036081u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetListByUrl: FileNotFoundException when attempting get list from Url {0} {1} {2}", listUrlName, ex3.Message, ex3.StackTrace);
			list = null;
		}
		return result;
	}

	internal static bool TryGetListByServerRelativeUrl(SPWeb web, string serverRelativeUrl, out SPList list)
	{
		list = null;
		if (web == null || string.IsNullOrEmpty(serverRelativeUrl))
		{
			return false;
		}
		try
		{
			list = web.GetList(serverRelativeUrl);
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(73887u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetListByServerRelativeUrl: ArgumentException when attempting get list from Url {0} {1} {2}", serverRelativeUrl, ex.Message, ex.StackTrace);
			list = null;
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(73888u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetListByServerRelativeUrl: SPException when attempting get list from Url {0} {1} {2}", serverRelativeUrl, ex2.Message, ex2.StackTrace);
			list = null;
		}
		catch (FileNotFoundException ex3)
		{
			ULS.SendTraceTag(73889u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetListByServerRelativeUrl: FileNotFoundException when attempting get list from Url {0} {1} {2}", serverRelativeUrl, ex3.Message, ex3.StackTrace);
			list = null;
		}
		return list != null;
	}

	internal static bool TryGetListByInternalID(SPWeb web, Guid listID, out SPList list)
	{
		return TryGetListByID(web, listID, attemptCleanup: true, out list);
	}

	internal static bool TryGetListByID(SPWeb web, Guid listID, bool attemptCleanup, out SPList list)
	{
		ConfirmNotNull(web, "web");
		ConfirmNotNull(listID, "listID");
		bool result = false;
		try
		{
			list = GetListByID(web, listID, attemptCleanup);
			result = list != null;
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(947156021u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetListByInternalID: ArgumentException when attempting get list from Url {0} {1} {2}", listID.ToString(), ex.Message, ex.StackTrace);
			list = null;
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(947156022u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetListByInternalID: SPException when attempting get list from Url {0} {1} {2}", listID.ToString(), ex2.Message, ex2.StackTrace);
			list = null;
		}
		catch (FileNotFoundException ex3)
		{
			ULS.SendTraceTag(947156023u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "TryGetListByInternalID: FileNotFoundException when attempting get list from Url {0} {1} {2}", listID.ToString(), ex3.Message, ex3.StackTrace);
			list = null;
		}
		return result;
	}

	internal static string GetUrlKeyValue(string url, string keyName)
	{
		int num = 0;
		int num2 = 0;
		if (url == null)
		{
			return null;
		}
		int num3 = url.IndexOf("&" + keyName + "=", StringComparison.OrdinalIgnoreCase);
		if (num3 < 0)
		{
			num3 = url.IndexOf("?" + keyName + "=", StringComparison.OrdinalIgnoreCase);
		}
		if (num3 < 0)
		{
			return null;
		}
		checked
		{
			num2 = url.IndexOf("&", num3 + 1, StringComparison.OrdinalIgnoreCase);
			if (num2 < 0)
			{
				num2 = url.Length;
			}
			num = num3 + keyName.Length + 2;
			return url.Substring(num, num2 - num);
		}
	}

	internal static string GetStringProperty(SPItem item, string propertyName)
	{
		string text = item[propertyName] as string;
		if (text == null)
		{
			text = "";
		}
		return text;
	}

	internal static string GetUrlFieldValue(SPListItem item, Guid fieldId)
	{
		string result = string.Empty;
		string textFieldValue = GetTextFieldValue(item, fieldId);
		if (!string.IsNullOrEmpty(textFieldValue))
		{
			SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue(textFieldValue);
			if (sPFieldUrlValue != null)
			{
				result = sPFieldUrlValue.Url;
			}
		}
		return result;
	}

	internal static void SetUrlFieldValue(SPListItem item, Guid fieldId, string value)
	{
		if (!string.IsNullOrEmpty(value))
		{
			item[fieldId] = new SPFieldUrlValue(SPHttpUtility.UrlPathEncode(SPHttpUtility.UrlPathDecode(value, allowHashParameter: true), allowHashParameter: true));
		}
		else
		{
			item[fieldId] = null;
		}
	}

	internal static string GetUrlProperty(SPItem item, string propertyName)
	{
		string result = string.Empty;
		string stringProperty = GetStringProperty(item, propertyName);
		if (!string.IsNullOrEmpty(stringProperty))
		{
			SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue(stringProperty);
			if (sPFieldUrlValue != null)
			{
				result = sPFieldUrlValue.Url;
			}
		}
		return result;
	}

	internal static void RunWithElevatedSite(SPSite siteNonElev, bool allowUnsafeUpdates, ElevatedSiteProcessor callWithElevatedSite)
	{
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			if (siteNonElev.UserToken != SPUserToken.SystemAccount)
			{
				using (SPSite sPSite = new SPSite(siteNonElev.ID, siteNonElev.Zone, SPUserToken.SystemAccount))
				{
					sPSite.AllowUnsafeUpdates = allowUnsafeUpdates;
					callWithElevatedSite(sPSite);
					return;
				}
			}
			bool allowUnsafeUpdates2 = false;
			try
			{
				allowUnsafeUpdates2 = siteNonElev.AllowUnsafeUpdates;
				siteNonElev.AllowUnsafeUpdates = allowUnsafeUpdates;
				callWithElevatedSite(siteNonElev);
			}
			finally
			{
				siteNonElev.AllowUnsafeUpdates = allowUnsafeUpdates2;
			}
		});
	}

	internal static void RunElevatedIfNecessary(SPSite siteNonElev, SPWeb webNonElev, Action<bool> callElevated)
	{
		if (webNonElev == null)
		{
			throw new ArgumentNullException("webNonElev");
		}
		if (webNonElev.CurrentUser == null || webNonElev.CurrentUser.UserToken != SPUserToken.SystemAccount || siteNonElev.HasAppPrincipalContext)
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				callElevated(obj: true);
			});
		}
		else
		{
			callElevated(obj: false);
		}
	}

	internal static void RunWithElevatedSiteAndWebEx(SPSite siteNonElev, SPWeb webNonElev, bool allowUnsafeUpdates, bool isImpersonationStateCheckBypassed, ElevatedSiteAndWebProcessor callWithElevatedSiteAndWeb)
	{
		RunElevatedIfNecessary(siteNonElev, webNonElev, delegate(bool elevated)
		{
			if (elevated)
			{
				using (SPSite sPSite = new SPSite(siteNonElev.ID, siteNonElev.Zone, SPUserToken.SystemAccount))
				{
					_ = isImpersonationStateCheckBypassed;
					sPSite.AllowUnsafeUpdates = allowUnsafeUpdates;
					using SPWeb sPWeb = sPSite.OpenWeb(webNonElev.ID);
					sPWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
					callWithElevatedSiteAndWeb(sPSite, sPWeb, isNewUserToken: true);
					return;
				}
			}
			if (allowUnsafeUpdates)
			{
				CmsSecurityUtilities.RunWithAllowUnsafeUpdates(webNonElev, delegate
				{
					callWithElevatedSiteAndWeb(siteNonElev, webNonElev, isNewUserToken: false);
				});
			}
			else
			{
				callWithElevatedSiteAndWeb(siteNonElev, webNonElev, isNewUserToken: false);
			}
		});
	}

	internal static void GetPublishedFile(SPWeb web, ULSCat ulsCategory, string fileUrl, out SPFile file, out SPListItem item)
	{
		item = null;
		file = GetCurrentFileVersionFromUrl(fileUrl, web);
		if (file != null)
		{
			item = file.Item;
			file = GetPublishedFileVersion(web, file);
		}
		else
		{
			ULS.SendTraceTag(2434819u, ulsCategory, ULSTraceLevel.High, "GetPublishedFile : Unable to get file for URL {0} .  Requested object is not an SPListItem.", fileUrl);
		}
	}

	private static SPFile GetPublishedFileVersion(SPWeb web, SPFile file)
	{
		SPFile sPFile = null;
		string serverRelativeUrl = file.ServerRelativeUrl;
		if (file.Level != SPFileLevel.Published)
		{
			ICacheManager manager = CacheManagerFactory.GetManager(web.Site);
			SPSite sPSite = null;
			try
			{
				sPSite = manager.ObjectFactory.SuperReaderSite;
				using SPWeb web2 = sPSite.OpenWeb(web.ID);
				sPFile = GetCurrentFileVersionFromUrl(serverRelativeUrl, web2);
				if (sPFile == null)
				{
					ULS.SendTraceTag(2434820u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.High, "GetPublishedFile : Unable to get published version of file for URL {0}. The file may not have a published version", serverRelativeUrl);
				}
			}
			finally
			{
				if (sPSite != null)
				{
					CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(sPSite);
				}
			}
		}
		else
		{
			sPFile = file;
		}
		return sPFile;
	}

	internal static SPFile GetCurrentFileVersionFromUrl(string url, SPWeb web)
	{
		ConfirmNotNullOrEmpty(url, "url");
		ConfirmNotNull(web, "web");
		SPFile result = null;
		SPListItem sPListItem = null;
		try
		{
			object listItem = web.GetListItem(url);
			if (listItem is SPListItem sPListItem2)
			{
				result = sPListItem2.File;
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(2434821u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "GetFileFromUrl: SPException when attempting get file Url {0} {1} {2}", url, ex.Message, ex.StackTrace);
			throw;
		}
		catch (FileNotFoundException ex2)
		{
			ULS.SendTraceTag(2434822u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "GetFileFromUrl: FileNotFoundException when attempting get file Url {0} {1} {2}", url, ex2.Message, ex2.StackTrace);
			throw;
		}
		catch (ArgumentException ex3)
		{
			ULS.SendTraceTag(2434823u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "GetFileFromUrl: ArgumentException when attempting get file Url {0} {1} {2}", url, ex3.Message, ex3.StackTrace);
			throw;
		}
		catch (PathTooLongException ex4)
		{
			ULS.SendTraceTag(2434824u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "GetFileFromUrl: PathTooLongException when attempting get file Url {0} {1} {2}", url, ex4.Message, ex4.StackTrace);
			throw;
		}
		return result;
	}

	internal static SPUserToken GetAnonymousUserToken(SPSite site)
	{
		string userName = string.Empty;
		SPUserToken userToken = null;
		userName = new SecurityIdentifier(WellKnownSidType.AnonymousSid, null).Translate(typeof(NTAccount)).Value;
		CmsSecurityUtilities.RunWithAllowUnsafeUpdates(site.RootWeb, delegate
		{
			try
			{
				userToken = site.RootWeb.EnsureUser(userName).UserToken;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(812255u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CommonUtilities.GetAnonymousUserToken(): Could get the 'Anonymous' for non-claims. Exception thrown was: '{0}' ", ex.ToString());
				if (site.WebApplication.UseClaimsAuthentication)
				{
					SPClaim claim = SPAllUserClaimProvider.CreateAuthenticatedUserClaim(authenticated: false);
					userName = SPClaimProviderManager.Local.EncodeClaim(claim);
					userToken = site.RootWeb.EnsureUser(userName).UserToken;
				}
			}
		});
		return userToken;
	}

	internal static SPUserToken GetAllAuthenticatedUsersUserToken(SPSite site)
	{
		string userName = string.Empty;
		SPUserToken userToken = null;
		userName = new SecurityIdentifier(WellKnownSidType.AuthenticatedUserSid, null).Translate(typeof(NTAccount)).Value;
		CmsSecurityUtilities.RunWithAllowUnsafeUpdates(site.RootWeb, delegate
		{
			try
			{
				userToken = site.RootWeb.EnsureUser(userName).UserToken;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1735143984u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CommonUtilities.GetUserNameForAllAuthenticatedUsers(): Could get the 'All Authenticated Users' for non-claims. Exception thrown was: '{0}' ", ex.ToString());
				if (site.WebApplication.UseClaimsAuthentication)
				{
					SPClaim claim = SPAllUserClaimProvider.CreateAuthenticatedUserClaim(authenticated: true);
					userName = SPClaimProviderManager.Local.EncodeClaim(claim);
					userToken = site.RootWeb.EnsureUser(userName).UserToken;
				}
			}
		});
		return userToken;
	}

	public static SPField TryGetField(SPFieldCollection fields, Guid fieldId)
	{
		SPField sPField = null;
		try
		{
			return fields[fieldId];
		}
		catch (ArgumentException)
		{
			return null;
		}
	}

	internal static SPList GetListByInternalID(SPWeb web, Guid listID)
	{
		return GetListByID(web, listID, attemptCleanup: true);
	}

	internal static SPList GetListByID(SPWeb web, Guid listID, bool attemptCleanup)
	{
		if (attemptCleanup)
		{
			try
			{
				if (listID != Guid.Empty)
				{
					return web.Lists[listID];
				}
			}
			catch (ArgumentException)
			{
				PublishingWeb.CleanupInternalIDs(PublishingWeb.GetPublishingWeb(web));
			}
			catch (SPException ex2)
			{
				if (-2130575322 == ex2.ErrorCode)
				{
					PublishingWeb.CleanupInternalIDs(PublishingWeb.GetPublishingWeb(web));
				}
			}
		}
		return web.Lists[listID];
	}

	internal static SPContentType GetContentType(SPWeb web, SPContentTypeId contentTypeId)
	{
		SPContentType sPContentType = web.AvailableContentTypes[contentTypeId];
		if (sPContentType == null)
		{
			throw new SPException(Resources.GetFormattedString("ContentTypeNotFoundInWeb", contentTypeId.ToString(), web.Url));
		}
		return sPContentType;
	}

	internal static string GetSiteCollectionRelativeUrlForPage(PublishingPage page)
	{
		string text = UrlUtility.EnsureTrailingSlash(GetSiteRelativeUrlForWeb(page.PublishingWeb.Web.ServerRelativeUrl, page.PublishingWeb.Web.Site)) + page.Url;
		return HttpUrlBuilder.CreateRelativeUrlFromPath(HttpUrlRelativity.SiteRelative, text.TrimStart('/')).ToString();
	}

	internal static string GetSiteRelativeUrlForWeb(string webServerRelativeUrl, SPSite site)
	{
		return GetSiteRelativeUrlForWeb(webServerRelativeUrl, site.ServerRelativeUrl);
	}

	internal static string GetSiteRelativeUrlForWeb(string webServerRelativeUrl)
	{
		return GetSiteRelativeUrlForWeb(webServerRelativeUrl, SPContext.Current.Site.ServerRelativeUrl);
	}

	private static string GetSiteRelativeUrlForWeb(string webServerRelativeUrl, string siteServerRelativeUrl)
	{
		string text = webServerRelativeUrl.Substring(siteServerRelativeUrl.Length);
		if (!text.StartsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			text = "/" + text;
		}
		return text;
	}

	internal static string GetSiteRelativeUrlFromFullUrl(string fullUrl)
	{
		if (string.IsNullOrEmpty(fullUrl))
		{
			return fullUrl;
		}
		Uri uri = new Uri(fullUrl);
		return HttpUtility.UrlDecode(uri.AbsolutePath);
	}

	internal static string GetServerUrlForSite(SPSite site)
	{
		string oldValue = EnsureEndsWithPathSeparator(site.ServerRelativeUrl);
		string text = EnsureEndsWithPathSeparator(site.Url);
		return text.Replace(oldValue, "/");
	}

	internal static string GetWebRelativeUrlForFile(string fileUrl, SPWeb web)
	{
		ConfirmNotNull(fileUrl, "fileUrl");
		ConfirmNotNull(web, "web");
		string text = fileUrl;
		string text2 = ConcatUrls(web.ServerRelativeUrl, string.Empty);
		if (text.StartsWith(text2, StringComparison.OrdinalIgnoreCase))
		{
			text = text.Substring(text2.Length);
		}
		else
		{
			ULS.SendTraceTag(1880259u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "CommonUtilities.GetWebRelativeUrlForFile(): Making the file url web relative has failed. The specified file is not under the specified web. File Url: '{0}', Web Url: '{1}'.", fileUrl, text2);
		}
		return text;
	}

	internal static string ReplaceFirst(string s, string oldValue, string newValue, StringComparison stringComparsion)
	{
		ConfirmNotNullOrEmpty(oldValue, "oldValue");
		string result = s;
		if (newValue == null)
		{
			newValue = string.Empty;
		}
		if (!string.IsNullOrEmpty(s))
		{
			int num = s.IndexOf(oldValue, stringComparsion);
			if (0 <= num && num < s.Length)
			{
				string text = string.Empty;
				if (num > 0)
				{
					text = s.Substring(0, num);
				}
				string text2 = string.Empty;
				int num2 = checked(num + oldValue.Length);
				if (num2 < s.Length)
				{
					text2 = s.Substring(num2);
				}
				result = text + newValue + text2;
			}
		}
		return result;
	}

	internal static bool GetBoolProperty(object o, bool defaultVal)
	{
		if (o == null)
		{
			return defaultVal;
		}
		return (bool)o;
	}

	internal static string GetTextFieldValue(SPListItem item, Guid fieldId)
	{
		string text = string.Empty;
		try
		{
			text = item[fieldId] as string;
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(2151826u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CommonUtilities.GetTextFieldValue(): Failed to get field with id = '{0}' due to exception '{1}'.", fieldId, ex);
		}
		if (text == null)
		{
			text = string.Empty;
		}
		return text;
	}

	internal static void SetTextFieldValue(SPListItem item, Guid fieldId, string value)
	{
		if (value == null)
		{
			value = string.Empty;
		}
		item[fieldId] = value;
	}

	internal static int GetIntFieldValue(SPListItem item, Guid fieldId, int defaultValue)
	{
		object obj = item[fieldId];
		if (obj == null)
		{
			return defaultValue;
		}
		return Convert.ToInt32(obj, CultureInfo.InvariantCulture);
	}

	internal static void SetIntFieldValue(SPListItem item, Guid fieldId, int value)
	{
		item[fieldId] = value;
	}

	internal static void SetBoolFieldValue(SPListItem item, Guid fieldId, bool value)
	{
		item[fieldId] = value;
	}

	internal static XmlNode GetAttributeNode(XmlNode schemaelt, string attribute, string attrvalue)
	{
		foreach (XmlNode childNode in schemaelt.ChildNodes)
		{
			XmlAttribute xmlAttribute = childNode.Attributes[attribute];
			if (xmlAttribute != null && xmlAttribute.Value == attrvalue)
			{
				return childNode;
			}
		}
		return null;
	}

	internal static SPUser GetUserFieldValue(SPListItem item, Guid fieldId)
	{
		string textFieldValue = GetTextFieldValue(item, fieldId);
		return LookUpUser(item.ParentList.ParentWeb, textFieldValue);
	}

	internal static string GetUserFieldLookupValue(SPListItem item, Guid fieldId)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		string textFieldValue = GetTextFieldValue(item, fieldId);
		if (string.IsNullOrEmpty(textFieldValue))
		{
			return string.Empty;
		}
		SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(textFieldValue);
		return sPFieldLookupValue.LookupValue;
	}

	internal static string GetUserNameFromNTUserName(string windowsUserName, SPWebApplication webApp)
	{
		ConfirmNotNullOrEmptyString(windowsUserName, "ntUserName");
		string result = string.Empty;
		int maxAllowedQueries = 0;
		using (new SPMonitoredScope("GetUserNameFromNTUserName", 50u, new SPSqlQueryCounter(maxAllowedQueries)))
		{
			try
			{
				if (webApp.UseClaimsAuthentication)
				{
					SPClaimProviderManager local = SPClaimProviderManager.Local;
					if (!(local != null))
					{
						ULS.SendTraceTag(2151829u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "CommonUtilities.GetUserNameFromNTUserName(): Unable to obtain claims user name for : '{0}' since the SPClaimProviderManager.Local is null and the web application is claims enabled.", windowsUserName);
						throw new InvalidOperationException();
					}
					if (!SPClaimProviderManager.IsEncodedClaim(windowsUserName))
					{
						SPClaim sPClaim = local.ConvertIdentifierToClaim(windowsUserName, SPIdentifierTypes.WindowsSamAccountName);
						if (sPClaim != null)
						{
							result = sPClaim.ToEncodedString();
						}
						else
						{
							ULS.SendTraceTag(2151827u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CommonUtilities.GetUserNameFromNTUserName(): The SPClaim for ntUserName '{0}'  is null", windowsUserName);
						}
					}
					else
					{
						ULS.SendTraceTag(2151828u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CommonUtilities.GetUserNameFromNTUserName(): The ntUserName '{0}'  is already claims encoded ", windowsUserName);
						result = windowsUserName;
					}
				}
				else
				{
					ULS.SendTraceTag(2151830u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CommonUtilities.GetUserNameFromNTUserName(): The web application is not claims enabled hence using the given user name.", windowsUserName);
					result = windowsUserName;
				}
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(2151831u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "CommonUtilities.GetUserNameFromNTUserName(): Unable to obtain claims user name for : '{0}'. Exception thrown was: '{1}' ", windowsUserName, ex);
				throw;
			}
		}
		return result;
	}

	internal static SPUser LookUpUser(SPWeb web, string userLookupValue)
	{
		SPUser result = null;
		if (!string.IsNullOrEmpty(userLookupValue))
		{
			try
			{
				SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(userLookupValue);
				result = web.AllUsers.GetByID(sPFieldLookupValue.LookupId);
			}
			catch (SPException ex)
			{
				if (ex.ErrorCode != -2146232832)
				{
					throw;
				}
				result = null;
			}
		}
		return result;
	}

	internal static void SplitDomainUserNames(string domainUserName, out string domainName, out string userName)
	{
		userName = string.Empty;
		domainName = string.Empty;
		if (!string.IsNullOrEmpty(domainUserName))
		{
			string[] array = domainUserName.Split("\\".ToCharArray(), 2, StringSplitOptions.None);
			if (array.Length == 1)
			{
				userName = array[0];
			}
			else if (array.Length == 2)
			{
				domainName = array[0];
				userName = array[1];
			}
		}
	}

	internal static T DeserializeObjectFromXml<T>(string serializedXml) where T : class
	{
		StringReader stringReader = null;
		XmlTextReader xmlTextReader = null;
		T val = null;
		try
		{
			stringReader = new StringReader(serializedXml);
			xmlTextReader = new XmlTextReader(stringReader);
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			XmlSerializer xmlSerializer = new XmlSerializer(typeof(T));
			return (T)xmlSerializer.Deserialize(xmlTextReader);
		}
		finally
		{
			xmlTextReader?.Close();
			stringReader?.Close();
		}
	}

	internal static T DeserializeObjectFromXmlStream<T>(MemoryStream serializedXml) where T : class
	{
		ConfirmNotNull(serializedXml, "serializedXml");
		XmlTextReader xmlTextReader = null;
		T val = null;
		try
		{
			xmlTextReader = new XmlTextReader(serializedXml);
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			XmlSerializer xmlSerializer = new XmlSerializer(typeof(T));
			return (T)xmlSerializer.Deserialize(xmlTextReader);
		}
		finally
		{
			xmlTextReader?.Close();
		}
	}

	internal static void SerializeObjectToXmlStream<T>(T t, XmlTextWriter xmlWriter) where T : class
	{
		ConfirmNotNull(xmlWriter, "xmlWriter");
		xmlWriter.WriteStartDocument();
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(T));
		xmlSerializer.Serialize(xmlWriter, t);
		xmlWriter.WriteEndDocument();
	}

	internal static string SerializeObjectToXml<T>(T t) where T : class
	{
		StringWriter stringWriter = null;
		XmlTextWriter xmlTextWriter = null;
		try
		{
			stringWriter = new StringWriter(new StringBuilder(), CultureInfo.InvariantCulture);
			xmlTextWriter = new XmlTextWriter(stringWriter);
			xmlTextWriter.WriteStartDocument();
			XmlSerializer xmlSerializer = new XmlSerializer(typeof(T));
			xmlSerializer.Serialize(xmlTextWriter, t);
			xmlTextWriter.WriteEndDocument();
			return stringWriter.GetStringBuilder().ToString();
		}
		finally
		{
			xmlTextWriter?.Close();
			stringWriter?.Close();
		}
	}

	internal static T GetFromUserProfileStorage<T>(string key) where T : class
	{
		return GetFromUserProfileStorage<T>(key, useCurrentWeb: false);
	}

	internal static T GetFromUserProfileStorage<T>(string key, bool useCurrentWeb) where T : class
	{
		SPWeb sPWeb = null;
		if (useCurrentWeb)
		{
			sPWeb = SPControl.GetContextWeb(HttpContext.Current);
		}
		else
		{
			SPSite contextSite = SPControl.GetContextSite(HttpContext.Current);
			sPWeb = contextSite.RootWeb;
		}
		SPList siteUserInfoList = sPWeb.SiteUserInfoList;
		SPUser currentUser = sPWeb.CurrentUser;
		SPListItem itemById = siteUserInfoList.GetItemById(currentUser.ID);
		Hashtable properties = itemById.Properties;
		return properties[key] as T;
	}

	internal static void SaveToUserProfileStorage<T>(string key, T data) where T : class
	{
		SaveToUserProfileStorage(key, data, useCurrentWeb: false);
	}

	internal static void SaveToUserProfileStorage<T>(string key, T data, bool useCurrentWeb) where T : class
	{
		SPWeb sPWeb = null;
		if (useCurrentWeb)
		{
			sPWeb = SPControl.GetContextWeb(HttpContext.Current);
		}
		else
		{
			SPSite contextSite = SPControl.GetContextSite(HttpContext.Current);
			sPWeb = contextSite.RootWeb;
		}
		bool allowUnsafeUpdates = false;
		try
		{
			allowUnsafeUpdates = sPWeb.AllowUnsafeUpdates;
			sPWeb.AllowUnsafeUpdates = true;
			SPList siteUserInfoList = sPWeb.SiteUserInfoList;
			SPUser currentUser = sPWeb.CurrentUser;
			SPListItem itemById = siteUserInfoList.GetItemById(currentUser.ID);
			Hashtable properties = itemById.Properties;
			properties.Remove(key);
			properties.Add(key, data);
			itemById.Update();
		}
		finally
		{
			if (sPWeb != null)
			{
				sPWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
			}
		}
	}

	internal static void InitializeDatePickerControl(SPContext context, DateTimeControl datePicker, bool dateOnly, bool isRequiredField, bool useAsEndDate, bool useTimeZoneAdjustment)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (datePicker == null)
		{
			throw new ArgumentNullException("datePicker");
		}
		SPRegionalSettings regionalSettings = context.RegionalSettings;
		datePicker.Calendar = (SPCalendarType)regionalSettings.CalendarType;
		datePicker.DateOnly = dateOnly;
		checked
		{
			datePicker.FirstDayOfWeek = (int)regionalSettings.FirstDayOfWeek;
			datePicker.FirstWeekOfYear = regionalSettings.FirstWeekOfYear;
			datePicker.HijriAdjustment = regionalSettings.AdjustHijriDays;
			if (!dateOnly)
			{
				datePicker.HoursMode24 = regionalSettings.Time24;
			}
			datePicker.IsRequiredField = isRequiredField;
			datePicker.LocaleId = (int)regionalSettings.LocaleId;
			if (useAsEndDate)
			{
				datePicker.MinDate = regionalSettings.TimeZone.UTCToLocalTime(DateTime.UtcNow);
			}
			datePicker.ShowWeekNumber = regionalSettings.ShowWeeks;
			datePicker.TimeZoneID = regionalSettings.TimeZone.ID;
			datePicker.UseTimeZoneAdjustment = useTimeZoneAdjustment;
			SetDatePickerFrameUrl(context.Web, datePicker);
		}
	}

	internal static void SetDatePickerFrameUrl(SPWeb web, DateTimeControl datePicker)
	{
		if (web != null && web.ServerRelativeUrl != "/" && !datePicker.DatePickerFrameUrl.StartsWith(web.ServerRelativeUrl, StringComparison.OrdinalIgnoreCase))
		{
			datePicker.DatePickerFrameUrl = web.ServerRelativeUrl + datePicker.DatePickerFrameUrl;
		}
	}

	internal static Collection<SPExportObject> ConvertToSPExportObjectCollection(string exportObjectsAsString)
	{
		Collection<SPExportObject> collection = new Collection<SPExportObject>();
		if (!string.IsNullOrEmpty(exportObjectsAsString))
		{
			string[] array = exportObjectsAsString.Split(objectDelimiter);
			string[] array2 = array;
			foreach (string text in array2)
			{
				if (!string.IsNullOrEmpty(text))
				{
					string[] array3 = text.Split(objectPropertyDelimiter);
					SPExportObject sPExportObject = new SPExportObject();
					sPExportObject.Id = new Guid(array3[0]);
					sPExportObject.Type = (SPDeploymentObjectType)Convert.ToInt32(array3[1], CultureInfo.InvariantCulture);
					sPExportObject.Url = array3[2];
					sPExportObject.ExcludeChildren = Convert.ToBoolean(array3[3], CultureInfo.InvariantCulture);
					if (sPExportObject.ExcludeChildren)
					{
						sPExportObject.IncludeDescendants = SPIncludeDescendants.Content;
					}
					else
					{
						sPExportObject.IncludeDescendants = SPIncludeDescendants.All;
					}
					collection.Add(sPExportObject);
				}
			}
		}
		return collection;
	}

	internal static string ConvertSPExportObjectCollectionToString(Collection<SPExportObject> exportObjects)
	{
		StringBuilder stringBuilder = new StringBuilder(checked(exportObjects.Count * 256));
		foreach (SPExportObject exportObject in exportObjects)
		{
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(objectDelimiter);
			}
			stringBuilder.Append(exportObject.Id);
			stringBuilder.Append(objectPropertyDelimiter);
			stringBuilder.Append(((int)exportObject.Type).ToString(CultureInfo.InvariantCulture));
			stringBuilder.Append(objectPropertyDelimiter);
			stringBuilder.Append(exportObject.Url);
			stringBuilder.Append(objectPropertyDelimiter);
			stringBuilder.Append(exportObject.ExcludeChildren ? "true" : "false");
		}
		return stringBuilder.ToString();
	}

	internal static void ValidateEmailAddresses(string emailAddresses)
	{
		ConfirmNotNullOrEmpty(emailAddresses, "emailAddresses");
		try
		{
			char[] separator = " ,;".ToCharArray();
			emailAddresses = emailAddresses.Trim();
			string[] array = emailAddresses.Split(separator);
			string[] array2 = array;
			foreach (string text in array2)
			{
				if (text.Trim().Length != 0)
				{
					new MailAddress(text);
				}
			}
		}
		catch (FormatException ex)
		{
			ULS.SendTraceTag(947288184u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "CommonUtilities.ValidateEmailAddresses(): Specified email addresses string is invalid. Exception thrown was: '{0}' ", ex.ToString());
			throw;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(913275509u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "CommonUtilities.ValidateEmailAddresses(): Specified email addresses string is invalid. Exception thrown was: '{0}' ", ex2.ToString());
			throw;
		}
	}

	internal static bool IsLinkUrlValid(string url)
	{
		if (string.IsNullOrEmpty(url))
		{
			return false;
		}
		bool result = false;
		string text = url;
		try
		{
			text = ValidateLinkUrl(url);
			result = true;
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(946305380u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CommonUtilities.IsLinkUrlValid(): The URL validation for [{0}] failed with the following message: {1}", text, ex.ToString());
		}
		return result;
	}

	internal static string ValidateLinkUrl(string url)
	{
		if ((long)url.Length > 2047L)
		{
			throw new ArgumentException(Resources.GetFormattedString("ErrorInvalidTextPropertyLength", 2047u));
		}
		if (url.StartsWith("\\\\", StringComparison.Ordinal) || url.StartsWith("//", StringComparison.Ordinal))
		{
			url = "file:" + url;
		}
		if (url.StartsWith("file:", StringComparison.Ordinal))
		{
			url = url.Replace("\\", "/");
		}
		if (!SPUrlUtility.IsProtocolAllowed(url, allowRelativeUrl: false) && !url.StartsWith("/", StringComparison.Ordinal) && !url.StartsWith("#", StringComparison.Ordinal))
		{
			throw new ArgumentException(Resources.GetString("ErrorInvalidLinkUrl"));
		}
		Uri uri = null;
		try
		{
			uri = new Uri(url, UriKind.RelativeOrAbsolute);
			if (uri == null)
			{
				ULS.SendTraceTag(946759783u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ValidateLinkUrl successfully constructed Uri");
			}
		}
		catch (UriFormatException)
		{
			throw new ArgumentException(Resources.GetString("ErrorInvalidLinkUrl"));
		}
		if (uri.IsAbsoluteUri && (uri.Scheme == Uri.UriSchemeHttp || uri.Scheme == Uri.UriSchemeHttps))
		{
			SPSite sPSite = null;
			try
			{
				sPSite = new SPSite(url);
				SPContext current = SPContext.Current;
				if (current != null && sPSite.ID == current.Site.ID)
				{
					Uri uri2 = new Uri(url, UriKind.Absolute);
					url = uri2.PathAndQuery;
				}
			}
			catch (FileNotFoundException)
			{
			}
			catch (UriFormatException)
			{
			}
			finally
			{
				sPSite?.Close();
			}
		}
		return url;
	}

	internal static long GetDirectorySize(string directoryPath)
	{
		long num = 0L;
		DirectoryInfo directoryInfo = new DirectoryInfo(directoryPath);
		FileInfo[] files = directoryInfo.GetFiles();
		foreach (FileInfo fileInfo in files)
		{
			num = checked(num + fileInfo.Length);
		}
		return num;
	}

	internal static void SendFileNotFoundResponse(Page page)
	{
		page.Response.StatusCode = 404;
		page.Response.Clear();
		page.Response.Flush();
		HttpContext.Current.ApplicationInstance.CompleteRequest();
	}

	internal static bool SendEmail(SPWeb web, string recipientAddresses, string subject, string emailBody, string contentType)
	{
		return SendEmail(web, recipientAddresses, string.Empty, subject, emailBody, contentType);
	}

	internal static bool SendEmail(SPWeb web, string recipientAddresses, string carbonCopyAddresses, string subject, string emailBody, string contentType)
	{
		bool flag = false;
		try
		{
			StringDictionary stringDictionary = new StringDictionary();
			stringDictionary.Add("to", recipientAddresses);
			stringDictionary.Add("cc", carbonCopyAddresses);
			stringDictionary.Add("content-type", contentType);
			stringDictionary.Add("subject", subject);
			if (string.Equals(contentType, "text/html", StringComparison.OrdinalIgnoreCase) && IsWebRtlLanguage(web))
			{
				emailBody = WrapStringInDirTag(emailBody, "rtl", null);
			}
			if (string.Equals(contentType, "text/html", StringComparison.OrdinalIgnoreCase))
			{
				StringBuilder stringBuilder = new StringBuilder();
				stringBuilder.Append("<div style=\"font-family: ");
				stringBuilder.Append(SPResource.GetString(CultureInfo.InvariantCulture, "SharingEmailBodyFontFamily").Replace('"', '\''));
				stringBuilder.Append(";\">");
				stringBuilder.Append(emailBody);
				stringBuilder.Append("</div>");
				emailBody = stringBuilder.ToString();
			}
			flag = SPUtility.SendEmail(web, stringDictionary, emailBody);
		}
		finally
		{
			if (!flag)
			{
				ULS.SendTraceTag(913275510u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "CommonUtilities.SendEmail() Failed. EmailSubject:'{0}', EmailBody:'{1}', ContentType:'{2}' ", subject, emailBody, contentType);
			}
		}
		return flag;
	}

	internal static bool IsWebRtlLanguage(SPWeb web)
	{
		return web.RegionalSettings.IsUIRightToLeft;
	}

	internal static string WrapStringInCorrectDirTag(SPWeb web, string s)
	{
		if (IsWebRtlLanguage(web))
		{
			return WrapStringInLtrTag(s);
		}
		return s;
	}

	internal static string WrapStringInLtrTag(string s)
	{
		return WrapStringInDirTag(s, "ltr", "right");
	}

	internal static string WrapStringInDirTag(string s, string tag, string alignment)
	{
		StringBuilder stringBuilder = new StringBuilder(checked(s.Length + 25));
		stringBuilder.Append("<DIV dir=");
		stringBuilder.Append(tag);
		if (!string.IsNullOrEmpty(alignment))
		{
			stringBuilder.Append(" align=");
			stringBuilder.Append(alignment);
		}
		stringBuilder.Append(">");
		stringBuilder.Append(s);
		stringBuilder.Append("</DIV>");
		return stringBuilder.ToString();
	}

	internal static void EnsureAuthentication(HttpContext context)
	{
		SPWeb web = null;
		if (context != null)
		{
			web = SPControl.GetContextWeb(context);
		}
		SPUtility.EnsureAuthentication(web);
	}

	internal static decimal GetFullVersionFromUIVersion(string uiVersion)
	{
		return decimal.Parse(uiVersion, NumberStyles.Number, CultureInfo.InvariantCulture);
	}

	internal static decimal GetMajorVersionFromUIVersion(string uiVersion)
	{
		decimal fullVersionFromUIVersion = GetFullVersionFromUIVersion(uiVersion);
		return decimal.Floor(fullVersionFromUIVersion);
	}

	internal static ScheduledItemVersion GetLatestMajorVersionScheduledItem(ScheduledItem scheduledItem, SPWeb parentWeb)
	{
		SPListItemVersion sPListItemVersion = null;
		SPFileVersion sPFileVersion = null;
		PublishingPage publishingPage = scheduledItem as PublishingPage;
		bool flag = publishingPage != null;
		try
		{
			if (scheduledItem.ListItem == null)
			{
				return null;
			}
			if (!scheduledItem.ListItem.File.Exists)
			{
				return null;
			}
			if (scheduledItem.ListItem.File.Level == SPFileLevel.Published)
			{
				if (flag)
				{
					return new PublishingPageVersion(publishingPage);
				}
				return new ScheduledItemVersion(scheduledItem);
			}
			SPListItemVersionCollection versions = scheduledItem.ListItem.Versions;
			foreach (SPListItemVersion item in versions)
			{
				if (item.Level == SPFileLevel.Published && (sPListItemVersion == null || item.VersionId > sPListItemVersion.VersionId))
				{
					sPListItemVersion = item;
				}
			}
			SPFileVersionCollection versions2 = scheduledItem.ListItem.File.Versions;
			foreach (SPFileVersion item2 in versions2)
			{
				if (item2.Level == SPFileLevel.Published && item2.IsCurrentVersion)
				{
					sPFileVersion = item2;
					break;
				}
			}
		}
		catch (SPException)
		{
			sPListItemVersion = null;
			sPFileVersion = null;
		}
		catch (ArgumentException)
		{
			sPListItemVersion = null;
			sPFileVersion = null;
		}
		if (sPListItemVersion != null && sPFileVersion != null)
		{
			if (flag)
			{
				return new PublishingPageVersion(sPListItemVersion, sPFileVersion, parentWeb);
			}
			return new ScheduledItemVersion(sPListItemVersion, parentWeb);
		}
		return null;
	}

	internal static bool IsMajorVersion(string uiVersion)
	{
		decimal fullVersionFromUIVersion = GetFullVersionFromUIVersion(uiVersion);
		decimal majorVersionFromUIVersion = GetMajorVersionFromUIVersion(uiVersion);
		return decimal.Compare(fullVersionFromUIVersion, majorVersionFromUIVersion) == 0;
	}

	internal static string MakeServerRelativeUrl(string url)
	{
		string serverRelativeUrl = SPContext.GetContext(HttpContext.Current).Site.ServerRelativeUrl;
		return concatenateUrls(serverRelativeUrl, url);
	}

	internal static bool IsUrlInSite(string url, SPSite site)
	{
		ConfirmNotNullOrEmptyString(url, "url");
		ConfirmNotNull(site, "site");
		bool result = false;
		try
		{
			object obj = site.RootWeb.GetObject(url);
			if (obj != null)
			{
				result = true;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(929460065u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "CommonUtilities.IsUrlInSite(): Specified Url '{0}' was not in the Site-collection at '{1}'. Exception: '{2}'", url, site.Url, ex.ToString());
		}
		return result;
	}

	private static string concatenateUrls(string urlA, string urlB)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(urlA);
		if (string.Compare("/", urlB, StringComparison.OrdinalIgnoreCase) == 0)
		{
			return stringBuilder.ToString();
		}
		if (urlA.EndsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			if (urlB.StartsWith("/", StringComparison.OrdinalIgnoreCase))
			{
				stringBuilder.Append(urlB.Substring(1));
			}
			else
			{
				stringBuilder.Append(urlB);
			}
		}
		else if (urlB.StartsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			stringBuilder.Append(urlB);
		}
		else
		{
			stringBuilder.Append("/");
			stringBuilder.Append(urlB);
		}
		return stringBuilder.ToString();
	}

	internal static string PrependContextLayoutsFolderWithoutStartSlash(string url)
	{
		return ConcatUrls(SPUtility.ContextLayoutsFolder, url);
	}

	internal static string PrependContextLayoutsFolderWithStartSlash(string url)
	{
		return EnsureUrlStartsWithSlash(PrependContextLayoutsFolderWithoutStartSlash(url));
	}

	internal static string EnsureUrlStartsWithSlash(string beforeUrl)
	{
		if (string.IsNullOrEmpty(beforeUrl))
		{
			return "/";
		}
		if (!beforeUrl.StartsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			return "/" + beforeUrl;
		}
		return beforeUrl;
	}

	internal static string EnsureUrlStartsAndEndsWithSlash(string beforeUrl)
	{
		return EnsureEndsWithPathSeparator(EnsureUrlStartsWithSlash(beforeUrl));
	}

	internal static string GetServerRelativeUrlForListItem(SPListItem listItem)
	{
		return EnsureEndsWithPathSeparator(listItem.Web.ServerRelativeUrl) + listItem.Url;
	}

	internal static string GetUniqueControlId(string baseName)
	{
		int num = 0;
		object obj = HttpContext.Current.Items["GetUniqueControlId"];
		if (obj != null)
		{
			num = checked((int)obj + 1);
		}
		HttpContext.Current.Items["GetUniqueControlId"] = num;
		string text = baseName;
		if (string.IsNullOrEmpty(text))
		{
			text = "GetUniqueControlId";
		}
		return text + num.ToString(CultureInfo.InvariantCulture);
	}

	internal static string GetUniqueSubWebUrl(SPWeb parentWeb, string defaultUrl)
	{
		try
		{
			if (parentWeb.Webs[defaultUrl] == null)
			{
				ULS.SendTraceTag(947288185u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "CommonUtilities.GetUniqueSubWebUrl(): Default Url '{0}' did not exist in web '{1}' so using that.", defaultUrl, parentWeb.ServerRelativeUrl);
				return defaultUrl;
			}
		}
		catch (ArgumentException)
		{
			ULS.SendTraceTag(947288186u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "CommonUtilities.GetUniqueSubWebUrl(): Default Url '{0}' did not exist in web '{1}' so using that.", defaultUrl, parentWeb.ServerRelativeUrl);
			return defaultUrl;
		}
		string text = defaultUrl;
		Hashtable hashtable = new Hashtable(StringComparer.OrdinalIgnoreCase);
		foreach (SPWeb web in parentWeb.Webs)
		{
			ULS.SendTraceTag(947288368u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "CommonUtilities.GetUniqueSubWebUrl(): Existing subweb url '{0}' found.", web.Name);
			hashtable.Add(web.Name, web.Name);
		}
		int num = 1;
		while (hashtable.ContainsKey(text) && (num = checked(num + 1)) < 100)
		{
			ULS.SendTraceTag(947288369u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "CommonUtilities.GetUniqueSubWebUrl(): Failed to generate a unique subweb url in web '{0}' with default url '{1}'", parentWeb.ServerRelativeUrl, defaultUrl);
			text = string.Format(CultureInfo.InvariantCulture, "{0}{1}", new object[2]
			{
				defaultUrl.ToString(CultureInfo.InvariantCulture),
				num.ToString(CultureInfo.InvariantCulture)
			});
		}
		if (hashtable.ContainsKey(text))
		{
			ULS.SendTraceTag(947288370u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "CommonUtilities.GetUniqueSubWebUrl(): Subweb url '{0}' already exists, trying again.", text);
			throw new SPException(Resources.GetFormattedString("ErrorFailedToGenerateUniqueWebUrl", parentWeb.ServerRelativeUrl, defaultUrl));
		}
		ULS.SendTraceTag(947288371u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "CommonUtilities.GetUniqueSubWebUrl(): Unique subweb url generated: '{0}'.", text);
		return text;
	}

	internal static bool IsOnHold(SPListItem item)
	{
		ConfirmNotNull(item, "item");
		int holdAndRecordStatus = getHoldAndRecordStatus(item);
		return ((ulong)holdAndRecordStatus & 0x1000uL) != 0;
	}

	internal static bool IsDeleteBlocked(SPListItem item)
	{
		ConfirmNotNull(item, "item");
		int holdAndRecordStatus = getHoldAndRecordStatus(item);
		return ((ulong)holdAndRecordStatus & 0x100uL) != 0;
	}

	internal static bool IsRecord(SPListItem item)
	{
		ConfirmNotNull(item, "item");
		int holdAndRecordStatus = getHoldAndRecordStatus(item);
		return ((ulong)holdAndRecordStatus & 0x10uL) != 0;
	}

	internal static bool IsLocked(SPListItem item)
	{
		ConfirmNotNull(item, "item");
		int holdAndRecordStatus = getHoldAndRecordStatus(item);
		return ((ulong)holdAndRecordStatus & 1uL) != 0;
	}

	internal static void GetHoldAndRecordInfo(SPListItem item, out bool isRecord, out bool isOnHold, out bool isLocked, out bool isBlockedDelete)
	{
		isRecord = false;
		isOnHold = false;
		isBlockedDelete = false;
		isLocked = false;
		int holdAndRecordStatus = GetHoldAndRecordStatus(item, parentListCheck: false);
		if (holdAndRecordStatus != 0)
		{
			isRecord = ((ulong)holdAndRecordStatus & 0x10uL) != 0;
			isOnHold = ((ulong)holdAndRecordStatus & 0x1000uL) != 0;
			isBlockedDelete = ((ulong)holdAndRecordStatus & 0x100uL) != 0;
			isLocked = ((ulong)holdAndRecordStatus & 1uL) != 0;
		}
	}

	internal static bool IsHoldEnabled(SPList list)
	{
		return IsHoldOrRecordsEnabled(list);
	}

	internal static bool IsHoldOrRecordsEnabled(SPList list)
	{
		if (list == null || list.Fields == null)
		{
			throw new ArgumentNullException("list");
		}
		return list.Fields.TryGetFieldByStaticName("_vti_ItemHoldRecordStatus") != null;
	}

	internal static int getHoldAndRecordStatus(SPListItem item)
	{
		return GetHoldAndRecordStatus(item, parentListCheck: true);
	}

	internal static int GetHoldAndRecordStatus(SPListItem item, bool parentListCheck)
	{
		int result = 0;
		if (!parentListCheck || GetBoolIprProperty(item.ParentList, "ecm_ListFieldsReadyForIPR") || IsHoldEnabled(item.ParentList))
		{
			try
			{
				if (item.Fields.Contains(FieldId.HoldRecordStatus))
				{
					object obj = item[FieldId.HoldRecordStatus];
					if (obj != null && !int.TryParse(obj.ToString(), out result))
					{
						result = 0;
					}
				}
			}
			catch (ArgumentException)
			{
				result = 0;
			}
		}
		return result;
	}

	internal static void AddEventHandler(SPEventReceiverDefinitionCollection sperdcol, string name, string assemblyName, string className, SPEventReceiverType type, int sequenceNumber, SPEventReceiverSynchronization synchronization)
	{
		if (sperdcol == null)
		{
			throw new ArgumentNullException("sperdcol");
		}
		if (string.IsNullOrEmpty(assemblyName))
		{
			throw new ArgumentNullException("Valid assembly name required");
		}
		ULS.SendTraceTag(1835625522u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "Ensuring event receiver with name={0} and type={1}.", name, (int)type);
		SPEventReceiverDefinition sPEventReceiverDefinition = GetEventHandler(sperdcol, name, type);
		bool flag = sPEventReceiverDefinition == null;
		if (flag)
		{
			ULS.SendTraceTag(1835625523u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Adding event receiver with name={0} and type={1}.", name, (int)type);
			sPEventReceiverDefinition = sperdcol.Add();
			sPEventReceiverDefinition.Name = name;
			sPEventReceiverDefinition.Type = type;
		}
		bool flag2 = flag;
		if (flag2 || sPEventReceiverDefinition.SequenceNumber != sequenceNumber)
		{
			sPEventReceiverDefinition.SequenceNumber = sequenceNumber;
			flag2 = true;
		}
		if (flag2 || sPEventReceiverDefinition.Assembly != assemblyName)
		{
			sPEventReceiverDefinition.Assembly = assemblyName;
			flag2 = true;
		}
		if (flag2 || sPEventReceiverDefinition.Class != className)
		{
			sPEventReceiverDefinition.Class = className;
			flag2 = true;
		}
		if (flag2 || sPEventReceiverDefinition.Synchronization != synchronization)
		{
			sPEventReceiverDefinition.Synchronization = synchronization;
		}
		if (flag2)
		{
			sPEventReceiverDefinition.Update();
		}
	}

	internal static bool TryGetHostHeaderUrl(SPSite site, SPUrlZone urlZone, out string url)
	{
		if (site.HostHeaderIsSiteName)
		{
			try
			{
				foreach (SPSiteUrl url2 in site.GetUrls())
				{
					if (url2.Zone.Equals(urlZone))
					{
						if (HttpUrlBuilder.TryCreate(url2.Url, out var builder, out var parseException))
						{
							url = builder.ToString(HttpUrlEncoding.Lax);
							return true;
						}
						ULS.SendTraceTag(2478606u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Failed to created UrlBuilder for zone '{0}': '{1}'", urlZone, parseException);
					}
				}
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(2478607u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Failed retrieving Site Urls for zone '{0}': '{1}'", urlZone, ex);
			}
			catch (InvalidOperationException ex2)
			{
				ULS.SendTraceTag(2478608u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Failed retrieving Site Urls for zone '{0}': '{1}'", urlZone, ex2);
			}
		}
		url = string.Empty;
		return false;
	}

	internal static SPEventReceiverDefinition GetEventHandler(SPEventReceiverDefinitionCollection sperdcol, string name, SPEventReceiverType type)
	{
		if (sperdcol == null)
		{
			throw new ArgumentNullException("sperdcol");
		}
		for (int i = 0; i < sperdcol.Count; i = checked(i + 1))
		{
			SPEventReceiverDefinition sPEventReceiverDefinition = sperdcol[i];
			if (sPEventReceiverDefinition.Type == type && sPEventReceiverDefinition.Name == name)
			{
				return sPEventReceiverDefinition;
			}
		}
		return null;
	}

	internal static void RemoveEventHandler(SPEventReceiverDefinitionCollection sperdcol, string name, SPEventReceiverType type)
	{
		if (sperdcol == null)
		{
			throw new ArgumentNullException("sperdcol");
		}
		checked
		{
			for (int num = sperdcol.Count - 1; num >= 0; num--)
			{
				SPEventReceiverDefinition sPEventReceiverDefinition = sperdcol[num];
				if (sPEventReceiverDefinition.Name == name && sPEventReceiverDefinition.Type == type)
				{
					sPEventReceiverDefinition.Delete();
				}
			}
		}
	}

	internal static void DeleteList(SPList list)
	{
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessListItems(list, delegate(SPListItem item)
		{
			SPFile file = item.File;
			if (file != null && file.CheckOutType != SPFile.SPCheckOutType.None)
			{
				file.UndoCheckOut();
			}
		}, (SPListItem item, Exception e) => true);
		list.Delete();
	}

	internal static void DeleteFolder(SPFolder folder)
	{
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessFilesInFolder(folder, fRecursive: false, delegate(SPFile file)
		{
			if (file != null && file.CheckOutType != SPFile.SPCheckOutType.None)
			{
				file.UndoCheckOut();
			}
		}, (SPFile file, Exception e) => true);
		folder.Delete();
	}

	internal static void DeleteFile(SPFile file)
	{
		if (file != null && file.Exists)
		{
			if (file.CheckOutType != SPFile.SPCheckOutType.None)
			{
				file.UndoCheckOut();
			}
			file.Delete();
		}
	}

	internal static void DeleteListItem(SPListItem item)
	{
		if (item != null)
		{
			ULS.SendTraceTag(1975907u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Console: Current page being deleted: {0}", CurrentUri.AbsoluteUri);
			if (ConsoleUtilities.ContextualSite.WebApplication.RecycleBinEnabled)
			{
				item.Recycle();
				ULS.SendTraceTag(1975936u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Recycled current page: {0}", CurrentUri.AbsoluteUri);
			}
			else
			{
				ULS.SendTraceTag(1975937u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Deleted current page: {0}", CurrentUri.AbsoluteUri);
				item.Delete();
			}
		}
	}

	internal static ICachedList GetCachedList(SPWeb web, Guid listId)
	{
		ICachedList cachedList = null;
		if (web == null || Guid.Empty == listId)
		{
			ULS.SendTraceTag(1698195063u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Unable to get a cached list because : 'web is null OR listId is null or empty'");
			return null;
		}
		ICacheManager managerForContextSite = CacheManagerFactory.GetManagerForContextSite();
		ICachedObjectFactory objectFactory = managerForContextSite.ObjectFactory;
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		ICachedArea cachedArea = objectFactory.CreateObject(publishingWeb);
		cachedList = cachedArea.GetChildListByGuid(listId);
		if (cachedList == null)
		{
			ULS.SendTraceTag(1698195064u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Unable to get a cached list with id '{0}' from web '{1}'", listId, web.ServerRelativeUrl);
		}
		return cachedList;
	}

	internal static bool IsSspAvailable()
	{
		return SPServiceContext.Current != null;
	}

	internal static string MakeClickableHtmlLink(SPWeb web, string url)
	{
		string s = MakeClickableHtmlLink(url, url);
		return WrapStringInCorrectDirTag(web, s);
	}

	internal static string MakeClickableHtmlLink(string url, string linkText)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<a href=\"");
		stringBuilder.Append(SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.NoEncode(url)));
		stringBuilder.Append("\" >");
		stringBuilder.Append(SPHttpUtility.HtmlEncode(linkText));
		stringBuilder.Append("</a>");
		return stringBuilder.ToString();
	}

	internal static SPContentType FindContentTypeOnList(SPContentTypeCollection listContentTypes, SPContentTypeId siteContentTypeId)
	{
		SPContentTypeId sPContentTypeId = listContentTypes.BestMatch(siteContentTypeId);
		if (sPContentTypeId == siteContentTypeId || sPContentTypeId.IsChildOf(siteContentTypeId))
		{
			return listContentTypes[sPContentTypeId];
		}
		return null;
	}

	internal static bool DoesFieldExists(SPFieldCollection fields, Guid fieldId)
	{
		bool result = true;
		try
		{
			_ = fields[fieldId];
		}
		catch (ArgumentException)
		{
			result = false;
		}
		return result;
	}

	internal static SPBasePermissions GetRightsRequiredForDraftVisibility(DraftVisibilityType draftVersionVisibility)
	{
		SPBasePermissions result = SPBasePermissions.FullMask;
		switch (draftVersionVisibility)
		{
		case DraftVisibilityType.Approver:
			result = SPBasePermissions.ApproveItems;
			break;
		case DraftVisibilityType.Author:
			result = SPBasePermissions.EditListItems;
			break;
		case DraftVisibilityType.Reader:
			result = SPBasePermissions.ViewListItems;
			break;
		}
		return result;
	}

	internal static uint ConvertToValidSQMValue(double value, int numberOfBits)
	{
		if (numberOfBits > 32 || numberOfBits < 1)
		{
			throw new ArgumentOutOfRangeException("numberOfBits");
		}
		checked
		{
			uint num = (uint)(Math.Pow(2.0, numberOfBits) - 1.0);
			if (value > (double)num)
			{
				return num;
			}
			if (value < 0.0)
			{
				return 0u;
			}
			return (uint)Math.Round(value);
		}
	}

	internal static string GetCheckoutUserName(SPFile file)
	{
		bool userStillExists;
		return GetCheckoutUserName(file, out userStillExists);
	}

	internal static string GetCheckoutUserName(SPFile file, out bool userStillExists)
	{
		userStillExists = true;
		string result = string.Empty;
		if (file != null && file.CheckOutType != SPFile.SPCheckOutType.None)
		{
			try
			{
				if (file.CheckedOutByUser != null)
				{
					result = file.CheckedOutByUser.Name.ToString(CultureInfo.CurrentUICulture);
				}
			}
			catch (SPException)
			{
				userStillExists = false;
				try
				{
					object obj = file.Properties["vti_sourcecontrolcheckedoutby"];
					if (obj != null)
					{
						result = obj.ToString();
					}
				}
				catch (ArgumentException)
				{
					return null;
				}
			}
			return result;
		}
		return null;
	}

	internal static uint GetCurrentUserOrWebCollationLCID(SPWeb currentWeb)
	{
		ConfirmNotNull(currentWeb, "currentWeb");
		SPUser currentUser = currentWeb.CurrentUser;
		uint num = 0u;
		if (currentUser != null && currentUser.RegionalSettings != null)
		{
			return currentUser.RegionalSettings.CollationLCID;
		}
		return currentWeb.RegionalSettings.CollationLCID;
	}

	internal static SPWebTemplate GetWebTemplate(SPSite site, uint lcid, string webTemplateName)
	{
		SPWebTemplateCollection webTemplates = site.GetWebTemplates(lcid);
		SPWebTemplateCollection customWebTemplates = site.GetCustomWebTemplates(lcid);
		SPWebTemplate result = null;
		try
		{
			result = webTemplates[webTemplateName];
		}
		catch (ArgumentException)
		{
			try
			{
				result = customWebTemplates[webTemplateName];
			}
			catch (ArgumentException)
			{
			}
		}
		return result;
	}

	internal static void EnableSiteFeature(SPSite site, Guid featureId)
	{
		ConfirmNotNull(site, "site");
		if (site.Features[featureId] == null)
		{
			ULS.SendTraceTag(947288372u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Activating feature: {0}", featureId);
			site.Features.Add(featureId);
		}
		else
		{
			ULS.SendTraceTag(947288373u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Feature '{0}' has already been activated on the site", featureId);
		}
	}

	internal static void EnableWebFeature(SPWeb web, Guid featureId)
	{
		ConfirmNotNull(web, "web");
		if (web.Features[featureId] == null)
		{
			ULS.SendTraceTag(947288374u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Activating feature: {0}", featureId);
			web.Features.Add(featureId);
		}
		else
		{
			ULS.SendTraceTag(947288375u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Feature '{0}' has already been activated on the web", featureId);
		}
	}

	internal static string GetDefaultMasterPagePreviewImageUrl(SPSite site)
	{
		return CommonUtility.ExpandUrlTokens("~sitecollection/_catalogs/masterpage/~language/Preview Images/DefaultMasterPage.png", site.RootWeb.ServerRelativeUrl, site.RootWeb.ServerRelativeUrl, new CultureInfo(Convert.ToInt32(site.RootWeb.Language)).Name);
	}

	internal static string GetDefaultPageLayoutPreviewImageUrl(SPSite site)
	{
		return CommonUtility.ExpandUrlTokens("~sitecollection/_catalogs/masterpage/~language/Preview Images/DefaultPageLayout.png", site.RootWeb.ServerRelativeUrl, site.RootWeb.ServerRelativeUrl, new CultureInfo(Convert.ToInt32(site.RootWeb.Language)).Name);
	}

	internal static string ToJson<t>(this t data)
	{
		return data.ToJson(null);
	}

	internal static string ToJson<t>(this t data, string name)
	{
		string result = string.Empty;
		if (data != null)
		{
			MemoryStream memoryStream = new MemoryStream();
			try
			{
				if (!string.IsNullOrEmpty(name))
				{
					byte[] bytes = Encoding.UTF8.GetBytes("var " + name + " = ");
					memoryStream.Write(bytes, 0, bytes.Length);
				}
				DataContractJsonSerializer dataContractJsonSerializer = new DataContractJsonSerializer(typeof(t));
				dataContractJsonSerializer.WriteObject(memoryStream, data);
				if (!string.IsNullOrEmpty(name))
				{
					byte[] bytes2 = Encoding.UTF8.GetBytes(";");
					memoryStream.Write(bytes2, 0, bytes2.Length);
				}
				result = Encoding.UTF8.GetString(memoryStream.ToArray());
			}
			finally
			{
				memoryStream.Close();
				memoryStream.Dispose();
			}
		}
		return result;
	}

	internal static void OutputJson<t>(this t data, Page page, string name)
	{
		if (data != null)
		{
			SPPageContentManager.RegisterClientScriptBlock(page, typeof(t), name, data.ToJson(name));
		}
	}

	internal static bool UIVersionsAreCompatible(int webVersion, string componentVersionStr)
	{
		if (string.IsNullOrEmpty(componentVersionStr))
		{
			return true;
		}
		if (webVersion == -1)
		{
			return true;
		}
		string pattern = "\\s+";
		Regex regex = new Regex(pattern);
		string text = regex.Replace(componentVersionStr, "");
		string[] array = text.Split(new char[1] { ';' }, StringSplitOptions.RemoveEmptyEntries);
		string[] array2 = array;
		foreach (string value in array2)
		{
			int num = Convert.ToInt32(value, CultureInfo.InvariantCulture);
			if (num == webVersion)
			{
				return true;
			}
		}
		return false;
	}

	internal static SPListItem GetListItemFromWeb(SPWeb web, string itemUrl)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return web.GetListItem(SPUrlUtility.CombineUrl(web.ServerRelativeUrl, itemUrl));
	}

	public static void BypassLocks(SPListItem item, BypassLockedItemDelegateMethod callWithLockingBypassed)
	{
		ConfirmNotNull(item, "item");
		ConfirmNotNull(callWithLockingBypassed, "callWithLockingBypassed");
		using (EventReceiverUtility.GetDisabledEventFiringScope())
		{
			if (item.FileSystemObjectType == SPFileSystemObjectType.File && IsLocked(item) && item.File != null && item.File.CheckOutType != SPFile.SPCheckOutType.None && item.File.CheckedOutByUser.ID == 1073741823)
			{
				if (item.Web.CurrentUser.ID != 1073741823)
				{
					throw new UnauthorizedAccessException();
				}
				string url = item.Url;
				string url2 = item.Web.Site.Url;
				item.File.UndoCheckOut();
				item = GetListItemFromWeb(item.Web, url);
				try
				{
					callWithLockingBypassed(item);
					return;
				}
				finally
				{
					try
					{
						item.File.CheckOut();
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1701601590u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "BypassLocks : Failed to CheckOut item : {0}. Exception Message : {1}, Stack Trace : {2}", item.File.Url, ex.Message, ex.StackTrace);
						using SPSite sPSite = new SPSite(url2);
						using SPWeb web = sPSite.OpenWeb();
						item = GetListItemFromWeb(web, url);
						item.File.CheckOut();
					}
				}
			}
			callWithLockingBypassed(item);
		}
	}

	internal static bool IsLayoutsPage(string layoutsPageUrl)
	{
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(SPContext.Current.Web);
		PageLayout[] availablePageLayouts = publishingWeb.GetAvailablePageLayouts();
		layoutsPageUrl = GetServerRelativeUrlFromFullUrl(layoutsPageUrl);
		PageLayout[] array = availablePageLayouts;
		foreach (PageLayout pageLayout in array)
		{
			if (string.Compare(layoutsPageUrl, pageLayout.ServerRelativeUrl, StringComparison.OrdinalIgnoreCase) == 0)
			{
				return true;
			}
		}
		return false;
	}

	internal static bool IsAbsoluteUrl(string strUrl)
	{
		bool result = true;
		int num = strUrl.IndexOf("//", StringComparison.Ordinal);
		if (num < 0 || num == checked(strUrl.Length - 2))
		{
			result = false;
		}
		return result;
	}

	internal static string GetServerRelativeUrlFromFullUrl(string strUrl)
	{
		checked
		{
			if (!string.IsNullOrEmpty(strUrl))
			{
				if (!IsAbsoluteUrl(strUrl))
				{
					throw new ArgumentNullException("strUrl");
				}
				int num = strUrl.IndexOf("//", StringComparison.Ordinal);
				int num2 = strUrl.IndexOf('/', num + 2);
				string text;
				if (num2 < 0)
				{
					text = "/";
				}
				else
				{
					text = strUrl.Substring(num2);
					if (text.Length > 1 && text[text.Length - 1] == '/')
					{
						text = text.Substring(0, text.Length - 1);
					}
				}
				return text;
			}
			return strUrl;
		}
	}

	internal static SPRegionalSettings GetContextRegionalSettings(SPWeb contextWeb)
	{
		if (contextWeb.CurrentUser != null && contextWeb.CurrentUser.RegionalSettings != null)
		{
			return contextWeb.CurrentUser.RegionalSettings;
		}
		return contextWeb.RegionalSettings;
	}

	internal static bool GetBooleanValueFromField(SPListItem item, Guid fieldId)
	{
		bool result = false;
		object fieldValueIfContains = GetFieldValueIfContains(item, fieldId);
		if (fieldValueIfContains != null)
		{
			result = (bool)fieldValueIfContains;
		}
		return result;
	}

	internal static Unit GetVideoDimensionInPixels(SPListItem item, Guid fieldId)
	{
		int num = 0;
		object fieldValueIfContains = GetFieldValueIfContains(item, fieldId);
		if (fieldValueIfContains != null)
		{
			num = (int)fieldValueIfContains;
		}
		return new Unit(num, UnitType.Pixel);
	}

	internal static string GetDefaultMediaSourceUrl(SPListItem videoSetItem)
	{
		if (videoSetItem == null || !videoSetItem.ContentTypeId.IsChildOf(MediaConstants.VideoSetContentTypeId))
		{
			return string.Empty;
		}
		string urlValueFromFieldIfContains = GetUrlValueFromFieldIfContains(videoSetItem, FieldId.VideoSetUserOverrideEncoding);
		if (string.IsNullOrEmpty(urlValueFromFieldIfContains))
		{
			urlValueFromFieldIfContains = GetUrlValueFromFieldIfContains(videoSetItem, FieldId.VideoSetDefaultEncoding);
		}
		if (string.IsNullOrEmpty(urlValueFromFieldIfContains))
		{
			urlValueFromFieldIfContains = GetUrlValueFromFieldIfContains(videoSetItem, FieldId.VideoSetExternalLink);
		}
		return urlValueFromFieldIfContains;
	}

	internal static string GetUrlValueFromFieldIfContains(SPListItem item, Guid fieldId)
	{
		string result = null;
		object fieldValueIfContains = GetFieldValueIfContains(item, fieldId);
		if (fieldValueIfContains != null)
		{
			SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue(fieldValueIfContains.ToString());
			result = sPFieldUrlValue.Url;
		}
		return result;
	}

	internal static object GetFieldValueIfContains(SPListItem item, Guid fieldId)
	{
		object result = null;
		if (item != null && fieldId != Guid.Empty && item.Fields.Contains(fieldId))
		{
			result = item[fieldId];
		}
		return result;
	}

	internal static void ActivateFeature(SPFeatureCollection features, Guid featureId, string project)
	{
		ULS.SendTraceTag(104007u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Adding Required {0} Features. Guid '{1}'", project, featureId.ToString());
		if (features[featureId] == null)
		{
			features.Add(featureId);
			ULS.SendTraceTag(104008u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Added Required {0} Features. Guid '{1}'", project, featureId.ToString());
		}
		else
		{
			ULS.SendTraceTag(104009u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Skipped Adding Required {0} Features. Guid '{1}' since it already exists", project, featureId.ToString());
		}
	}

	internal static void DeactivateFeature(SPFeatureCollection features, Guid featureId, string project)
	{
		ULS.SendTraceTag(2371935u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Deactivating feature {0} Features. Guid '{1}'", project, featureId.ToString());
		if (features[featureId] != null)
		{
			features.Remove(featureId);
			ULS.SendTraceTag(2371936u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Deactivated feature {0} Features. Guid '{1}'", project, featureId.ToString());
		}
		else
		{
			ULS.SendTraceTag(2371937u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Skipped deactivating {0} Features. Guid '{1}' since it already deactivated", project, featureId.ToString());
		}
	}

	internal static object RunActionOnListItemFromUrl(string source, object additionalData, SPListItemActionDelegate itemDelegate)
	{
		ConfirmNotNull(source, "source");
		if (SPUrlUtility.IsUrlRelative(source) && SPContext.Current != null && SPContext.Current.Site != null)
		{
			source = SPUtility.GetFullUrl(SPContext.Current.Site, source);
		}
		object result = null;
		SPSite sPSite = null;
		SPWeb sPWeb = null;
		SPListItem sPListItem = null;
		using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
		{
			using (new SPMonitoredScope("CommonUtilities: RunActionOnListItemFromUrl - trying to get the item", 2147483647u, new SPSqlQueryCounter()))
			{
				try
				{
					sPSite = new SPSite(source);
					sPWeb = sPSite.OpenWeb();
					if (sPWeb == null)
					{
						throw new FileNotFoundException();
					}
					Uri uri = new Uri(source);
					if (SPUtility.DetermineRedirectUrl(uri.LocalPath, SPRedirectFlags.Default, HttpContext.Current, string.Empty, out var _))
					{
						object obj = sPWeb.GetObject(source);
						if (obj != null)
						{
							sPListItem = obj as SPListItem;
							if (sPListItem == null && obj is SPFile && !string.IsNullOrEmpty(uri.Query))
							{
								NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(uri.Query);
								if (nameValueCollection != null && nameValueCollection.Count >= 2 && Guid.TryParse(nameValueCollection["List"], out var result2) && int.TryParse(nameValueCollection["ID"], out var result3))
								{
									SPList sPList = sPWeb.Lists[result2];
									sPListItem = sPList.GetItemById(result3);
								}
							}
						}
					}
				}
				catch (UriFormatException ex)
				{
					ULS.SendExceptionTag(82522u, ULSCat.msoulscat_CMS_Publishing, ex, "CommonUtilities: RunActionOnListItemFromUrl failed due to {0}. Stacktrace: {1}.", ex.Message, ex.StackTrace);
				}
				catch (FileNotFoundException ex2)
				{
					ULS.SendExceptionTag(82523u, ULSCat.msoulscat_CMS_Publishing, ex2, "CommonUtilities: RunActionOnListItemFromUrl failed due to {0}. Stacktrace: {1}.", ex2.Message, ex2.StackTrace);
				}
				catch (ArgumentException ex3)
				{
					ULS.SendExceptionTag(82524u, ULSCat.msoulscat_CMS_Publishing, ex3, "CommonUtilities: RunActionOnListItemFromUrl failed due to {0}. Stacktrace: {1}.", ex3.Message, ex3.StackTrace);
				}
				catch (UnauthorizedAccessException ex4)
				{
					ULS.SendExceptionTag(82525u, ULSCat.msoulscat_CMS_Publishing, ex4, "CommonUtilities: RunActionOnListItemFromUrl failed due to {0}. Stacktrace: {1}.", ex4.Message, ex4.StackTrace);
				}
				finally
				{
					if (itemDelegate != null)
					{
						using (new SPMonitoredScope("CommonUtilities: RunActionOnListItemFromUrl - running delegate on the item", 2147483647u, new SPSqlQueryCounter()))
						{
							result = itemDelegate(sPListItem, additionalData);
						}
					}
					sPWeb?.Close();
					sPSite?.Close();
				}
			}
		}
		return result;
	}

	internal static bool IsFatalException(Exception ex)
	{
		if (!(ex is AccessViolationException) && !(ex is AppDomainUnloadedException) && !(ex is OutOfMemoryException) && !(ex is StackOverflowException) && !(ex is SecurityException) && !(ex is SEHException) && !(ex is ThreadAbortException) && !(ex is BadImageFormatException))
		{
			return ex is MissingMethodException;
		}
		return true;
	}

	internal static Dictionary<string, string> GetMimeMap(HttpContext context)
	{
		Dictionary<string, string> mimeMap = new Dictionary<string, string>();
		string metabasePath = "IIS://" + context.Server.MachineName + "/MimeMap";
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			DirectoryEntry directoryEntry = new DirectoryEntry(metabasePath);
			PropertyValueCollection propertyValueCollection = directoryEntry.Properties["MimeMap"];
			Type type = propertyValueCollection[0].GetType();
			foreach (object item in propertyValueCollection)
			{
				string text = (string)type.InvokeMember("Extension", BindingFlags.GetProperty, null, item, null, CultureInfo.InvariantCulture);
				string value = (string)type.InvokeMember("MimeType", BindingFlags.GetProperty, null, item, null, CultureInfo.InvariantCulture);
				mimeMap[text.ToUpperInvariant()] = value;
			}
		});
		return mimeMap;
	}

	internal static void SetDefaultContentType(SPList list, SPContentTypeId contentTypeId)
	{
		ULS.SendTraceTag(832347u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SetDefaultContentType: Start: set content type having id '{0}' as the default content type on list '{1}' in web '{2}'.", contentTypeId, list.Title, list.ParentWeb.ServerRelativeUrl);
		SPFolder rootFolder = list.RootFolder;
		SetDefaultContentType(rootFolder, contentTypeId);
		ULS.SendTraceTag(832350u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SetDefaultContentType: End: set content type having id '{0}' as the default content type on list '{1}' in web '{2}'.", contentTypeId, list.Title, list.ParentWeb.ServerRelativeUrl);
	}

	internal static void SetDefaultContentType(SPFolder folder, SPContentTypeId contentTypeId)
	{
		IList<SPContentType> contentTypeOrder = folder.ContentTypeOrder;
		SPContentType sPContentType = null;
		int i;
		for (i = 0; i < contentTypeOrder.Count; i = checked(i + 1))
		{
			sPContentType = contentTypeOrder[i];
			if (sPContentType.Id.IsChildOf(contentTypeId))
			{
				break;
			}
		}
		if (sPContentType != null && i < contentTypeOrder.Count)
		{
			if (i == 0)
			{
				ULS.SendTraceTag(832348u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SetDefaultContentType: content type having id '{0}' is already the default one in folder '{1}'.", contentTypeId, folder.ServerRelativeUrl);
			}
			else
			{
				contentTypeOrder.RemoveAt(i);
				contentTypeOrder.Insert(0, sPContentType);
				folder.UniqueContentTypeOrder = contentTypeOrder;
				folder.Update();
			}
		}
		else
		{
			ULS.SendTraceTag(832349u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "SetDefaultContentType: content type having id '{0}' is not found in folder '{1}'.", contentTypeId, folder.ServerRelativeUrl);
		}
	}

	internal static void RemoveContentTypeFromMasterPageGalleryNewMenu(SPList masterPageList, SPContentTypeId contentTypeId)
	{
		ULS.SendTraceTag(550292u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Start: remove content type having id '{0}' from ContentTypeOrder of the master page gallery.", contentTypeId);
		SPFolder rootFolder = masterPageList.RootFolder;
		IList<SPContentType> contentTypeOrder = rootFolder.ContentTypeOrder;
		for (int i = 0; i < contentTypeOrder.Count; i = checked(i + 1))
		{
			SPContentType sPContentType = contentTypeOrder[i];
			if (sPContentType.Id.IsChildOf(contentTypeId))
			{
				ULS.SendTraceTag(550293u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Found content type having id '{0}'.", contentTypeId);
				contentTypeOrder.RemoveAt(i);
				rootFolder.UniqueContentTypeOrder = contentTypeOrder;
				rootFolder.Update();
				break;
			}
		}
		ULS.SendTraceTag(550294u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "End: remove content type having id '{0}' from ContentTypeOrder of the master page gallery.", contentTypeId);
	}

	internal static string ToQueryString(NameValueCollection nvc, bool appendToExistingQueryString)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0}{1}", new object[2]
		{
			appendToExistingQueryString ? "&" : "?",
			string.Join("&", Array.ConvertAll(nvc.AllKeys, (string key) => string.Format(CultureInfo.InvariantCulture, "{0}={1}", new object[2]
			{
				HttpUtility.UrlEncode(key),
				SPHttpUtility.UrlKeyValueEncode(nvc[key])
			})))
		});
	}

	internal static bool IsUrlContainsQueryString(string url)
	{
		return url.IndexOf("?", StringComparison.OrdinalIgnoreCase) >= 0;
	}

	internal static List<SPDocumentLibrary> GetActionableDocumentLibraries(SPWeb web, bool requireAddListItemsPermissions)
	{
		using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
		{
			List<SPDocumentLibrary> list = new List<SPDocumentLibrary>();
			foreach (SPList list2 in web.Lists)
			{
				try
				{
					if (list2 is SPDocumentLibrary { Hidden: false } sPDocumentLibrary && SPBaseType.DocumentLibrary == sPDocumentLibrary.BaseType && SPListTemplateType.WebPageLibrary != sPDocumentLibrary.BaseTemplate && !sPDocumentLibrary.IsCatalog && (!requireAddListItemsPermissions || (requireAddListItemsPermissions && list2.DoesUserHavePermissions(SPBasePermissions.AddListItems, checkFolder: false))))
					{
						list.Add(sPDocumentLibrary);
					}
				}
				catch (UnauthorizedAccessException)
				{
				}
				catch (SPException)
				{
				}
			}
			return list;
		}
	}

	internal static int GetBestDefaultAssetLibraryIndex(SPWeb web, List<SPDocumentLibrary> lists, List<string> suggestedBrowserLocations)
	{
		var source = lists.Select((SPDocumentLibrary list, int index) => new
		{
			List = list,
			Index = index
		});
		int result = -1;
		var enumerable = source.Where(l => l.List.IsSiteAssetsLibrary);
		if (enumerable.Count() == 1)
		{
			return enumerable.FirstOrDefault().Index;
		}
		if (suggestedBrowserLocations != null && suggestedBrowserLocations.Count > 0)
		{
			return result;
		}
		if (enumerable.Count() > 1)
		{
			source = enumerable;
			result = source.FirstOrDefault().Index;
		}
		string[] array = new string[3]
		{
			SPUtility.GetLocalizedString("$Resources:cmscore,ListNameImages;", "cmscore", web.Language),
			SPUtility.GetLocalizedString("$Resources:cmscore,ListNameRootImages;", "cmscore", web.Language),
			SPUtility.GetLocalizedString("$Resources:core,webpageassetList;", "core", web.Language)
		};
		foreach (string name in array)
		{
			if (!string.IsNullOrEmpty(name))
			{
				enumerable = source.Where(l => l.List.Title.Equals(name));
				if (enumerable.Count() >= 1)
				{
					return enumerable.FirstOrDefault().Index;
				}
			}
		}
		return result;
	}

	internal static void LoadXmlString(XmlDocument xmldoc, string strXml)
	{
		if (xmldoc == null)
		{
			throw new ArgumentNullException("xmldoc");
		}
		using StringReader input = new StringReader(strXml);
		using XmlTextReader xmlTextReader = new XmlTextReader(input);
		xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
		xmldoc.Load(xmlTextReader);
	}

	internal static Guid GetSubscriptionIdForSite(SPSite site)
	{
		Guid guid = Guid.Empty;
		if (site.SiteSubscription != null)
		{
			guid = site.SiteSubscription.Id.Id;
		}
		if (guid == Guid.Empty)
		{
			return SPServiceApplicationUtilities.DefaultPartitionId;
		}
		return guid;
	}

	[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
	internal static Guid GetSubscriptionIdForSite(TaxonomySession taxonomySession)
	{
		SPSiteSubscriptionIdentifier siteSubscriptionId = taxonomySession.Context.ServiceContext.SiteSubscriptionId;
		if (siteSubscriptionId.Id == Guid.Empty)
		{
			return SPServiceApplicationUtilities.DefaultPartitionId;
		}
		return siteSubscriptionId.Id;
	}

	internal static string ConvertToValidUrlFileName(string leafName)
	{
		return ConvertToValidUrlFileName(leafName, '-');
	}

	internal static string ConvertToValidUrlFileName(string leafName, char charToReplaceInvalidChar)
	{
		if (string.IsNullOrEmpty(leafName))
		{
			throw new ArgumentNullException("leafName");
		}
		if (SPUrlUtility.IsLegalFileName(leafName))
		{
			return leafName;
		}
		StringBuilder stringBuilder = new StringBuilder();
		if (charToReplaceInvalidChar != 0 && !SPUrlUtility.IsLegalCharInUrl(charToReplaceInvalidChar))
		{
			ULS.SendTraceTag(1585699u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ConvertToValidUrlFileName: Ignoring replacement character {0} since it is illegal", charToReplaceInvalidChar);
			charToReplaceInvalidChar = '\0';
		}
		bool flag = charToReplaceInvalidChar != '\0';
		string text = leafName.Trim().Trim('.');
		char c = '\0';
		bool flag2 = false;
		char[] array = text.ToCharArray();
		foreach (char c2 in array)
		{
			if (!SPUrlUtility.IsLegalCharInUrl(c2) || (c2 == '.' && c == '.'))
			{
				flag2 = true;
				continue;
			}
			if (flag2 && flag)
			{
				stringBuilder.Append(charToReplaceInvalidChar);
				flag2 = false;
			}
			stringBuilder.Append(c2);
			c = c2;
		}
		return stringBuilder.ToString();
	}

	internal static Control FindControlByWalking(Control namingContainer, string id)
	{
		Control control = null;
		ULS.ShipAssertTag(1639518u, ULSCat.msoulscat_CMS_Publishing, namingContainer != null, "The namingContainer parameter cannot be null");
		ULS.ShipAssertTag(1639519u, ULSCat.msoulscat_CMS_Publishing, !string.IsNullOrEmpty(id), "The id parameter cannot be null or empty");
		control = namingContainer.FindControl(id);
		if (control != null)
		{
			return control;
		}
		return FindControlByWalkingInner(namingContainer.Page, id);
	}

	internal static Control FindControlByWalkingInner(Control rootControl, string id)
	{
		if (string.Compare(rootControl.ID, id, StringComparison.OrdinalIgnoreCase) == 0)
		{
			return rootControl;
		}
		foreach (Control control2 in rootControl.Controls)
		{
			Control control = FindControlByWalkingInner(control2, id);
			if (control != null)
			{
				return control;
			}
		}
		return null;
	}

	internal static string GetRegionContentAsDesignTimeHtmlIfSingleRegionDesigner(string baseDesignTimeHtml, DesignerRegionCollection regions)
	{
		string result = baseDesignTimeHtml;
		if (regions != null && regions.Count == 1 && regions[0] is EditableDesignerRegion editableDesignerRegion && !string.IsNullOrWhiteSpace(editableDesignerRegion.Content))
		{
			result = editableDesignerRegion.Content;
		}
		return result;
	}

	internal static string GetRealCurrentAbsoluteUriOrEmptyString()
	{
		string result = string.Empty;
		if (CurrentUri != null && CurrentUri.AbsoluteUri != null)
		{
			result = CurrentUri.AbsoluteUri;
		}
		return result;
	}

	internal static bool IsNewFriendlyUrlFlightEnabled()
	{
		return IsGlobalSnapshotFeatureEnabled(ExpFeatureId.PointPublishingNewFriendlyUrls);
	}

	internal static bool IsTitleSubtitleTextOnlyFlightEnabled()
	{
		return VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.WexAuthoringTitleSubtitleTextOnly);
	}

	internal static bool IsGlobalSnapshotFeatureEnabled(ExpFeatureId featureId)
	{
		bool result = false;
		VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
		if (globalSnapshot != null)
		{
			IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(featureId, new KeyValuePair<string, string>[0]);
			if (expFeature != null)
			{
				result = expFeature.Enabled;
			}
		}
		return result;
	}

	internal static void AddOrUpdateProperty(SPWeb web, string propertyName, string targetValue)
	{
		SPPropertyBag properties = web.Properties;
		if (properties.ContainsKey(propertyName))
		{
			string text = properties[propertyName];
			string output = string.Format(CultureInfo.InvariantCulture, "Changing value for [propertyName={0}], [currentValue={1}], [targetValue={2}]", new object[3] { propertyName, text, targetValue });
			ULS.SendTraceTag(4777306u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, output);
			properties[propertyName] = ((targetValue == null) ? string.Empty : targetValue);
		}
		else
		{
			string output2 = string.Format(CultureInfo.InvariantCulture, "Adding value for [propertyName={0}] to [targetValue={1}]", new object[2] { propertyName, targetValue });
			ULS.SendTraceTag(4777307u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, output2);
			properties.Add(propertyName, (targetValue == null) ? string.Empty : targetValue);
		}
		properties.Update();
	}

	internal static void AddOrUpdateProperty(SPList list, string propertyName, string targetValue)
	{
		if (list != null && list.RootFolder != null && list.RootFolder.Properties != null)
		{
			Hashtable properties = list.RootFolder.Properties;
			properties[propertyName] = targetValue;
		}
	}

	internal static string GetStringProperty(SPWeb web, string propertyName)
	{
		SPPropertyBag properties = web.Properties;
		if (properties.ContainsKey(propertyName))
		{
			return properties[propertyName];
		}
		return string.Empty;
	}

	internal static string GetStringProperty(SPList list, string propertyName)
	{
		string result = string.Empty;
		if (list != null && list.RootFolder != null && list.RootFolder.Properties != null)
		{
			result = GetStringProperty(list.RootFolder.Properties, propertyName, string.Empty);
		}
		return result;
	}

	internal static int GetIntegerProperty(SPWeb web, string propertyName)
	{
		SPPropertyBag properties = web.Properties;
		string empty = string.Empty;
		int result = 0;
		if (properties.ContainsKey(propertyName))
		{
			empty = properties[propertyName];
			ValidateString("currentValue", empty);
			if (int.TryParse(empty, out result))
			{
				return result;
			}
			string output = string.Format(CultureInfo.InvariantCulture, "GetIntegerProperty: The string value [{0}] can not be parsed.", new object[1] { empty });
			ULS.SendTraceTag(4777308u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, output);
		}
		return result;
	}

	internal static void ValidateNotNull(string name, object value)
	{
		if (value == null)
		{
			ArgumentNullException ex = new ArgumentNullException(name);
			ULS.SendExceptionTag(4777309u, ULSCat.msoulscat_CMS_Publishing, ex);
			throw ex;
		}
	}

	internal static void ValidateString(string name, string value)
	{
		ValidateNotNull(name, value);
		if (value.Trim().Length == 0)
		{
			ArgumentException ex = new ArgumentException(name);
			ULS.SendExceptionTag(4777310u, ULSCat.msoulscat_CMS_Publishing, ex);
			throw ex;
		}
	}

	internal static T ParseEnum<T>(string value, T defaultValue)
	{
		if (Enum.IsDefined(typeof(T), value))
		{
			return (T)Enum.Parse(typeof(T), value);
		}
		if (int.TryParse(value, out var result) && Enum.IsDefined(typeof(T), result))
		{
			return (T)Enum.ToObject(typeof(T), result);
		}
		string output = string.Format(CultureInfo.InvariantCulture, "ParseEnum: The string value [{0}] can not be parsed.", new object[1] { value });
		ULS.SendTraceTag(4777311u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, output);
		return defaultValue;
	}

	internal static TaxonomyField GetVideoCategoryField(SPList channelList)
	{
		TaxonomyField taxonomyField = null;
		if (channelList.Fields.Contains(FieldId.VideoCategory))
		{
			taxonomyField = channelList.Fields[FieldId.VideoCategory] as TaxonomyField;
		}
		if (taxonomyField == null)
		{
			throw new ArgumentException("The specified list must have a VideoCategory field.");
		}
		return taxonomyField;
	}

	internal static void BindVideoCategoryForChannel(SPList channelList, Guid termStoreId, Guid termSetId)
	{
		TaxonomyField videoCategoryField = GetVideoCategoryField(channelList);
		videoCategoryField.SspId = termStoreId;
		videoCategoryField.TermSetId = termSetId;
		videoCategoryField.Update();
	}

	internal static Guid GetTermSetIdForVideoCategory(SPList channelList)
	{
		TaxonomyField videoCategoryField = GetVideoCategoryField(channelList);
		return videoCategoryField.TermSetId;
	}

	internal static Guid GetTermStoreIdForVideoCategory(SPList channelList)
	{
		TaxonomyField videoCategoryField = GetVideoCategoryField(channelList);
		return videoCategoryField.SspId;
	}

	internal static SPGroup AddSPGroup(SPWeb web, SPUser owner, SPGroup groupOwner, string locGroupResourceName, string locGroupResourceDesc, bool addOwnerToGroup, bool setGroupOwnerToItself)
	{
		ConfirmNotNull(web, "web");
		SPGroup sPGroup = null;
		ULS.SendTraceTag(6140307u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Adding security group. Name='{0}'", locGroupResourceName);
		sPGroup = GetGroup(web, locGroupResourceName);
		if (sPGroup == null)
		{
			ULS.SendTraceTag(6140308u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Group does not exist. Creating group for web: {0}", web.Url);
			string name = NormalizeSharePointGroupName(locGroupResourceName, web.Title);
			SPGroupCollection siteGroups = web.SiteGroups;
			SPUser defaultUser = (addOwnerToGroup ? owner : null);
			SPMember owner2 = ((groupOwner != null) ? ((SPPrincipal)groupOwner) : ((SPPrincipal)owner));
			siteGroups.Add(name, owner2, defaultUser, locGroupResourceDesc);
			sPGroup = web.SiteGroups[name];
			UpdateGroupDescInUserInfoList(web, sPGroup, locGroupResourceDesc, locGroupResourceDesc);
		}
		if (setGroupOwnerToItself && sPGroup.Owner.ID != sPGroup.ID)
		{
			sPGroup.Owner = sPGroup;
			sPGroup.Update();
		}
		return sPGroup;
	}

	internal static void AddSPRole(SPWeb web, string locRoleResourceName, string locRoleResourceDesc)
	{
		AddSPRole(web, locRoleResourceName, locRoleResourceDesc, SPRoleType.None, SPBasePermissions.EmptyMask);
	}

	internal static void AddSPRole(SPWeb web, string locRoleResourceName, string locRoleResourceDesc, SPRoleType baseRole, SPBasePermissions permissionsMask)
	{
		ConfirmNotNull(web, "web");
		ULS.SendTraceTag(6140309u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Adding security role. Name='{0}'", locRoleResourceName);
		SPRoleDefinition sPRoleDefinition = GetSPRoleDefinition(web, locRoleResourceName);
		if (sPRoleDefinition == null)
		{
			ULS.SendTraceTag(6140310u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "Role does not exist. Creating role for web: {0}", web.Url);
			sPRoleDefinition = new SPRoleDefinition();
			sPRoleDefinition.Name = locRoleResourceName;
			sPRoleDefinition.Description = locRoleResourceDesc;
			if (baseRole != SPRoleType.None)
			{
				SPRoleDefinition byType = web.RoleDefinitions.GetByType(baseRole);
				sPRoleDefinition.BasePermissions = byType.BasePermissions;
			}
			if (permissionsMask != SPBasePermissions.EmptyMask)
			{
				sPRoleDefinition.BasePermissions |= permissionsMask;
			}
			web.RoleDefinitions.Add(sPRoleDefinition);
		}
	}

	internal static void GrantPermissionsToGroup(SPWeb web, SPGroup group, SPRoleDefinition roleDefinition)
	{
		ConfirmNotNull(web, "web");
		ConfirmNotNull(group, "group");
		ConfirmNotNull(roleDefinition, "roleDefinition");
		ULS.SendTraceTag(6140311u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Granting permissions to group. Name='{0}'", group.Name);
		SPRoleDefinitionBindingCollection sPRoleDefinitionBindingCollection = new SPRoleDefinitionBindingCollection();
		sPRoleDefinitionBindingCollection.Add(roleDefinition);
		SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(group);
		sPRoleAssignment.ImportRoleDefinitionBindings(sPRoleDefinitionBindingCollection);
		web.RoleAssignments.AddToCurrentScopeOnly(sPRoleAssignment);
	}

	internal static SPRoleDefinition GetSPRoleDefinition(SPWeb web, string roleName)
	{
		ConfirmNotNull(web, "web");
		SPRoleDefinition result = null;
		int count = web.RoleDefinitions.Count;
		for (int i = 0; i < count; i = checked(i + 1))
		{
			SPRoleDefinition sPRoleDefinition = web.RoleDefinitions[i];
			if (string.Compare(sPRoleDefinition.Name, roleName, ignoreCase: true, web.UICulture) == 0)
			{
				result = sPRoleDefinition;
				break;
			}
		}
		return result;
	}

	internal static void AddAllUsersToGroup(SPSite site, SPGroup group, bool isEveryone)
	{
		ConfirmNotNull(site, "site");
		ConfirmNotNull(site.RootWeb, "site.RootWeb");
		ConfirmNotNull(site.WebApplication, "site.WebApplication");
		ConfirmNotNull(group, "group");
		SPWeb rootWeb = site.RootWeb;
		SPUser sPUser = null;
		if (site.WebApplication.UseClaimsAuthentication)
		{
			try
			{
				if (isEveryone)
				{
					string versionedString = SPResource.GetVersionedString15(site, site.RootWeb.UICulture, "AllUsersAuthenticatedClaimValue");
					sPUser = EnsureClaimUser(site, includeShareByEmailGuestUsers: true, versionedString);
				}
				else
				{
					string displayName = SPResource.GetString(site.RootWeb.UICulture, "AllUsersExceptExternalClaimValue");
					sPUser = EnsureClaimUser(site, includeShareByEmailGuestUsers: false, displayName);
				}
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(6140312u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Monitorable, "Unable to add AllAuthenticatedUsersSid as an SPUser. This is normal in a non-Claims-Auth case. Exception: '{0}'", ex.ToString());
			}
		}
		else
		{
			try
			{
				string value = new SecurityIdentifier(WellKnownSidType.AuthenticatedUserSid, null).Translate(typeof(NTAccount)).Value;
				SPResource.GetVersionedString15(site, site.RootWeb.UICulture, "AllUsersAuthenticatedClaimValue");
				sPUser = rootWeb.EnsureUser(value);
			}
			catch (SPException ex2)
			{
				ULS.SendTraceTag(6140313u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Monitorable, "Unable to add Windows-Auth-AllAuthenticatedUsers as an SPUser. This is normal in a non-Windows-Auth case. Exception: '{0}'", ex2.ToString());
			}
		}
		if (sPUser != null)
		{
			group.AddUser(sPUser);
		}
	}

	private static SPUser EnsureClaimUser(SPSite site, bool includeShareByEmailGuestUsers, string displayName)
	{
		ConfirmNotNull(site, "site");
		ConfirmNotNull(site.RootWeb, "site.RootWeb");
		SPWeb rootWeb = site.RootWeb;
		Uri context = new Uri(site.Url);
		SPClaimProviderOperationOptions mode = SPClaimProviderOperationOptions.None;
		string[] providerNames = null;
		SPUser result = null;
		SPAllUsersClaimArguments arguments = new SPAllUsersClaimArguments(context, authenticatedUsers: true, includeShareByEmailGuestUsers);
		SPClaim sPClaim = SPClaimProviderOperations.CreateClaim(context, mode, providerNames, arguments);
		if (sPClaim != null)
		{
			ULS.SendTraceTag(6140314u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "Found a claim for includeShareByEmailGuestUsers = '{0}'.  Ensuring that the corresponding user has the correct display name.", includeShareByEmailGuestUsers);
			string logonName = SPClaimProviderManager.Local.EncodeClaim(sPClaim);
			result = rootWeb.EnsureUser(logonName);
		}
		else
		{
			ULS.SendTraceTag(6140315u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "Did not find a claim for includeShareByEmailGuestUsers = '{0}'.  No corresponding user to create or modify.", includeShareByEmailGuestUsers);
		}
		return result;
	}

	internal static SPGroup GetGroup(SPWeb web, string locGroupResourceName)
	{
		ConfirmNotNull(web, "web");
		locGroupResourceName = NormalizeSharePointGroupName(locGroupResourceName, web.Title);
		return GetSPGroup(web, locGroupResourceName);
	}

	private static SPGroup GetSPGroup(SPWeb web, string groupName)
	{
		ConfirmNotNull(web, "web");
		SPGroup result = null;
		int count = web.SiteGroups.Count;
		for (int i = 0; i < count; i = checked(i + 1))
		{
			SPGroup sPGroup = web.SiteGroups[i];
			if (string.Compare(sPGroup.Name, groupName, ignoreCase: true, web.Locale) == 0)
			{
				result = sPGroup;
				break;
			}
		}
		return result;
	}

	private static void UpdateGroupDescInUserInfoList(SPWeb web, SPGroup group, string groupDesc, string groupDescRichText)
	{
		ConfirmNotNull(web, "web");
		ConfirmNotNull(group, "group");
		SPFieldMultiLineText sPFieldMultiLineText = null;
		try
		{
			SPField sPField = web.SiteUserInfoList.Fields[SPBuiltInFieldId.Notes];
			sPFieldMultiLineText = sPField as SPFieldMultiLineText;
		}
		catch (ArgumentException)
		{
			ULS.SendTraceTag(6140316u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "CommonUtilities.UpdateGroupDescInUserInfoList: Notes field does not exist on the user info list for web: {0}", web.Url);
		}
		if (sPFieldMultiLineText != null)
		{
			string empty = string.Empty;
			empty = ((!sPFieldMultiLineText.RichText) ? groupDesc : groupDescRichText);
			SPListItem itemByIdSelectedFields = web.SiteUserInfoList.GetItemByIdSelectedFields(group.ID);
			itemByIdSelectedFields[sPFieldMultiLineText.InternalName] = empty;
			itemByIdSelectedFields.Update();
		}
	}

	internal static string NormalizeSharePointGroupName(string name, string webTitle)
	{
		name = name.Trim();
		checked
		{
			int num = name.Length - 255;
			if (num > 0)
			{
				name = name.Replace(webTitle, webTitle.Substring(0, webTitle.Length - num));
				if (name.Length > 255)
				{
					name = name.Substring(0, 255);
				}
			}
			char[] array = name.ToCharArray();
			for (int i = 0; i < array.Length; i++)
			{
				if ("/\\[]:|<>+=;,?*'\"@".IndexOf(array[i]) >= 0)
				{
					array[i] = '_';
				}
			}
			return new string(array);
		}
	}
}
