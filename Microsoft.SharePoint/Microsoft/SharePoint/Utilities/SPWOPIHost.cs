using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Net;
using System.Security;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Web;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.Office.OpenWebApplication;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.IdentityModel.OAuth2;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Utilities;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal static class SPWOPIHost
{
	private const string WopiSessionContextCookieName = "WOPISessionContext";

	private const string CorrelationIdHeaderName = "X-CorrelationId";

	internal const string WOPIFramePage = "WopiFrame.aspx";

	internal const string WOPIFrameSecurePage = "WopiFrame2.aspx";

	internal const string CreateNewDocumentPage = "CreateNewDocument.aspx";

	internal const string WOPISignInPage = "SignInRedirector.aspx";

	internal const string WOPISignInPageUrlParam = "RedirectUrl";

	internal const string OneNoteNotebookProgId = "OneNote.Notebook";

	internal const string ExcelLegacyWebServiceProgId = "Excel.LegacyWebService";

	internal const string ExcelLegacyWebServiceRestriction = "LEGACYWEBSERVICE";

	internal const string SyndicationRestriction = "SYNDICATE";

	internal const string c_strNoUniqueIdRedirect = "NoUniqueIdRedirect";

	private const string _wopiPath = "/_vti_bin/wopi.ashx";

	private const string _wopiFileSubpath = "files/";

	private const string _wopiFolderSubpath = "folders/";

	private const string _documentTemplateIdName = "id";

	private const string _frameItemIdName = "sourcedoc";

	private const string _frameActionName = "action";

	private const string _frameSourceFieldForECB = "source={Source}";

	private const string _progIdName = "progid";

	private const string _frameModeName = "framemode";

	private const string _frameModeProxy = "proxy";

	private const string _enableRoamingParamName = "wdEnableRoaming";

	private const string FileAbbr = "F";

	private const string FolderAbbr = "O";

	private const char FileRepDelimeter = 'm';

	internal const string MainFileAttribute = "d";

	private static List<ActionEntry> _discoveryActions = null;

	private static long _discoveryVersion = SPConstants.InvalidRowVersion;

	private static char ApplicationContextSeparator = ';';

	private static Dictionary<string, SPWOPIAction> _actionMap = LoadActionMap();

	private static Dictionary<SPWOPIAction, string> _actionReverseMap = LoadActionReverseMap();

	internal static bool AttemptedGetWopiRedirectXml = false;

	internal static List<ActionEntry> DiscoveryActionEntries
	{
		get
		{
			if (SPFileUrlRedirectManager.Local == null)
			{
				return null;
			}
			if (_discoveryVersion != SPFileUrlRedirectManager.Local.Version)
			{
				_discoveryVersion = SPFileUrlRedirectManager.Local.Version;
				_discoveryActions = SPFileUrlRedirectManager.Local.DiscoveryServerToActionsMap.ToDiscoveryActions();
			}
			return _discoveryActions;
		}
	}

	internal static Dictionary<string, SPWOPIAction> ActionMap => _actionMap;

	internal static bool ReadSecureStore(SPSite site, string applicationId, out SecureString username, out SecureString password, out bool isGroup, out bool isWindows, out string failReason)
	{
		username = null;
		password = null;
		isGroup = false;
		isWindows = false;
		bool flag = false;
		failReason = string.Empty;
		try
		{
			SecureStoreHelper secureStoreHelper = new SecureStoreHelper(site);
			SecureStoreCredentialCollection restrictedCredentials = secureStoreHelper.GetRestrictedCredentials(applicationId);
			bool flag2 = false;
			foreach (ISecureStoreCredential item in restrictedCredentials)
			{
				if (flag || item == null)
				{
					continue;
				}
				switch (item.CredentialType)
				{
				case SecureStoreCredentialType.UserName:
					if (username != null || (flag2 && isWindows))
					{
						flag = true;
						break;
					}
					flag2 = true;
					username = item.Credential.Copy();
					break;
				case SecureStoreCredentialType.Password:
					if (password != null || (flag2 && isWindows))
					{
						flag = true;
						break;
					}
					flag2 = true;
					password = item.Credential.Copy();
					break;
				case SecureStoreCredentialType.WindowsUserName:
					if (username != null || (flag2 && !isWindows))
					{
						flag = true;
						break;
					}
					flag2 = true;
					isWindows = true;
					username = item.Credential.Copy();
					break;
				case SecureStoreCredentialType.WindowsPassword:
					if (password != null || (flag2 && !isWindows))
					{
						flag = true;
						break;
					}
					flag2 = true;
					isWindows = true;
					password = item.Credential.Copy();
					break;
				default:
					flag = true;
					break;
				}
			}
			if (username == null || password == null)
			{
				flag = true;
				failReason = string.Format(CultureInfo.InvariantCulture, "{0}{1}", new object[2]
				{
					(username == null) ? "Username is absent. " : string.Empty,
					(password == null) ? "Password is absent. " : string.Empty
				});
			}
			if (!flag && SecureStoreHelper.GetSecureStoreProvider() is ISecureStoreProviderExtended secureStoreProviderExtended)
			{
				ULS.SendTraceTag(1917085u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.VerboseEx, "SPWOPIHost.ReadSecureStore - found extended store");
				ITargetApplicationDefinition targetApplication = secureStoreProviderExtended.GetTargetApplication(applicationId);
				if (targetApplication != null && (targetApplication.Type & TargetApplicationType.Group) != TargetApplicationType.Individual)
				{
					isGroup = true;
				}
			}
		}
		catch (Exception ex)
		{
			if (SPUtility.FIsFatalException(ex))
			{
				throw;
			}
			flag = true;
			failReason = (string.IsNullOrEmpty(failReason) ? ex.Message : failReason);
			ULS.SendTraceTag(1917086u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPWOPIHost.ReadSecureStore unexpected exception [e: {0}]", ex);
		}
		if (flag)
		{
			ULS.SendTraceTag(1917087u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.High, "SPWOPIHost.ReadSecureStore - read inconsistent data");
			return false;
		}
		return true;
	}

	[Conditional("DEBUG")]
	private static void ValidateCacheConsistency()
	{
		if (!SPFileUrlRedirectManager.Local.HasDiscoveryXml)
		{
			if (_discoveryActions != null && _discoveryActions.Count > 0)
			{
				throw new InvalidDataException("XMl in config DB is empty but cached discovery data is not.");
			}
			return;
		}
		List<ActionEntry> list = SPFileUrlRedirectManager.Local.DiscoveryServerToActionsMap.ToDiscoveryActions();
		if (list.Count != _discoveryActions.Count)
		{
			throw new InvalidDataException("Cached discovery data is not consistent with XMl in config DB.");
		}
		foreach (ActionEntry item in list)
		{
			if (!_discoveryActions.Contains(item))
			{
				throw new InvalidDataException("Cached discovery data is not consistent with XMl in config DB.");
			}
		}
	}

	private static Dictionary<string, SPWOPIAction> LoadActionMap()
	{
		Dictionary<string, SPWOPIAction> dictionary = new Dictionary<string, SPWOPIAction>(StringComparer.OrdinalIgnoreCase);
		dictionary["edit"] = SPWOPIAction.Edit;
		dictionary["editnew"] = SPWOPIAction.EditNew;
		dictionary["view"] = SPWOPIAction.View;
		dictionary["embedview"] = SPWOPIAction.EmbedView;
		dictionary["default"] = SPWOPIAction.Default;
		dictionary["mobileview"] = SPWOPIAction.MobileView;
		dictionary["imagepreview"] = SPWOPIAction.ImagePreview;
		dictionary["formsubmit"] = SPWOPIAction.FormSubmit;
		dictionary["formedit"] = SPWOPIAction.FormEdit;
		dictionary["interactivepreview"] = SPWOPIAction.InteractivePreview;
		dictionary["rest"] = SPWOPIAction.Rest;
		dictionary["syndicate"] = SPWOPIAction.Syndicate;
		dictionary["legacywebservice"] = SPWOPIAction.LegacyWebService;
		dictionary["rtc"] = SPWOPIAction.RealTimeService;
		return dictionary;
	}

	private static Dictionary<SPWOPIAction, string> LoadActionReverseMap()
	{
		Dictionary<SPWOPIAction, string> dictionary = new Dictionary<SPWOPIAction, string>();
		foreach (string key in _actionMap.Keys)
		{
			dictionary[_actionMap[key]] = key;
		}
		return dictionary;
	}

	internal static string GetAccessToken(SPFile file, string proofKeyId, SPUrlZone zone, string restriction, out long ttl)
	{
		SPWeb web = file.Web;
		bool hasEditLicense = true;
		if (web.CurrentUser != null && !web.CurrentUser.IsShareByLinkGuestUser)
		{
			hasEditLicense = web.Site.WebApplication.IsUserLicensedForEntity("OfficeWebAppsEdit");
		}
		return GetAccessToken(web, file.UniqueId, proofKeyId, zone, file.EffectiveRawPermissions, hasEditLicense, restriction, out ttl);
	}

	internal static string GetAccessToken(SPFolder folder, string proofKeyId, SPUrlZone zone, string restriction, out long ttl)
	{
		SPWeb parentWeb = folder.ParentWeb;
		bool hasEditLicense = true;
		if (parentWeb.CurrentUser != null && !parentWeb.CurrentUser.IsShareByLinkGuestUser)
		{
			hasEditLicense = parentWeb.Site.WebApplication.IsUserLicensedForEntity("OfficeWebAppsEdit");
		}
		return GetAccessToken(parentWeb, folder.UniqueId, proofKeyId, zone, folder.EffectiveRawPermissions, hasEditLicense, restriction, out ttl);
	}

	internal static string GetAccessToken(SPFile file, WopiTokenContext tokenContext, out long ttl)
	{
		return GetAccessToken(file.Web, file.UniqueId, tokenContext.ProofKeyId, tokenContext.Zone, file.EffectiveRawPermissions, tokenContext.HasEditLicense, tokenContext.Restriction, out ttl);
	}

	internal static string GetAccessTokenForAuthenticatedWopi(SPFile file, WopiTokenContext tokenContext)
	{
		if (file == null)
		{
			throw new ArgumentNullException("file");
		}
		if (tokenContext == null)
		{
			throw new ArgumentNullException("tokenContext");
		}
		if (file.Web == null)
		{
			return string.Empty;
		}
		DateTime validTo;
		return SPOAuth2SecurityTokenManager.IssueVerificationLoopbackTokenString(new Uri(GetWOPIEndpoint(file.Web)), file.Web.CurrentUser, GetApplicationContext(file.Web.CurrentUser, file.UniqueId, tokenContext.ProofKeyId, tokenContext.Zone, tokenContext.HasEditLicense, file.EffectiveRawPermissions, tokenContext.Restriction, tokenContext.ApplicationId), out validTo);
	}

	internal static string GetAccessToken(SPFolder folder, WopiTokenContext tokenContext, out long ttl)
	{
		return GetAccessToken(folder.ParentWeb, folder.UniqueId, tokenContext.ProofKeyId, tokenContext.Zone, folder.EffectiveRawPermissions, tokenContext.HasEditLicense, tokenContext.Restriction, out ttl);
	}

	private static string GetAccessToken(SPWeb web, Guid uniqueId, string proofKeyId, SPUrlZone zone, SPBasePermissions perms, bool hasEditLicense, string restriction, out long ttl)
	{
		ttl = 0L;
		if (web == null)
		{
			return string.Empty;
		}
		DateTime validTo;
		string result = (((!SPIdentityContext.Current.IsAnonymous || (web.CurrentUser != null && web.CurrentUser.IsShareByLinkGuestUser)) && (!IsExcelLegacyWebService(restriction) || SPContext.Current != null || !(SPServiceContext.Current != null))) ? SPOAuth2SecurityTokenManager.IssueLoopbackTokenString(new Uri(GetWOPIEndpoint(web)), web.CurrentUser, GetApplicationContext(web.CurrentUser, uniqueId, proofKeyId, zone, hasEditLicense, perms, restriction), out validTo) : SPOAuth2SecurityTokenManager.IssueLoopbackTokenString(new Uri(GetWOPIEndpoint(web)), SPIdentityContext.Current, GetApplicationContext(null, uniqueId, proofKeyId, zone, hasEditLicense, perms, restriction), out validTo));
		if (DateTime.MinValue == validTo)
		{
			ttl = 0L;
		}
		else
		{
			ttl = SPUtility.ConvertDateTimeToJavaScriptTimeStamp(validTo);
		}
		return result;
	}

	private static bool IsExcelLegacyWebService(string restriction)
	{
		return "LEGACYWEBSERVICE".Equals(restriction);
	}

	internal static bool FPermsMatchTokenContext(SPBasePermissions perms, WopiTokenContext context)
	{
		if (!string.IsNullOrEmpty(context.UserUniqueId))
		{
			return true;
		}
		return perms == context.Permissions;
	}

	private static string GetApplicationContext(SPUser currentUser, Guid uniqueId, string proofKeyId, SPUrlZone zone, bool hasEditLicense, SPBasePermissions perms, string restriction, string applicationId = null)
	{
		StringBuilder stringBuilder = new StringBuilder(uniqueId.ToString("N"));
		stringBuilder.Append(ApplicationContextSeparator);
		stringBuilder.Append(proofKeyId);
		stringBuilder.Append(ApplicationContextSeparator);
		stringBuilder.Append(zone.ToString());
		stringBuilder.Append(ApplicationContextSeparator);
		if (currentUser != null && currentUser.IsShareByLinkGuestUser)
		{
			stringBuilder.Append(Guid.NewGuid().ToString("N"));
			stringBuilder.Append(ApplicationContextSeparator);
			stringBuilder.Append(ApplicationContextSeparator);
			stringBuilder.Append(bool.TrueString);
		}
		else
		{
			stringBuilder.Append(ApplicationContextSeparator);
			ulong num = (ulong)perms;
			stringBuilder.Append(num.ToString("X", CultureInfo.InvariantCulture));
			stringBuilder.Append(ApplicationContextSeparator);
			stringBuilder.Append(hasEditLicense.ToString());
		}
		stringBuilder.Append(ApplicationContextSeparator);
		stringBuilder.Append(restriction);
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthenticatedWopi) && SPGlobal.IsSPO && applicationId != null)
		{
			stringBuilder.Append(ApplicationContextSeparator);
			stringBuilder.Append(applicationId);
		}
		return stringBuilder.ToString();
	}

	internal static WopiTokenContext ParseApplicationContext(string applicationContext)
	{
		if (string.IsNullOrEmpty(applicationContext))
		{
			throw new ArgumentNullException("applicationContext");
		}
		string empty = string.Empty;
		string[] array = applicationContext.Split(ApplicationContextSeparator);
		WopiTokenContext wopiTokenContext = new WopiTokenContext();
		wopiTokenContext.ItemUniqueId = ((array.Length >= 1) ? array[0] : string.Empty);
		wopiTokenContext.ProofKeyId = ((array.Length >= 2) ? array[1] : string.Empty);
		empty = ((array.Length >= 3) ? array[2] : string.Empty);
		wopiTokenContext.UserUniqueId = ((array.Length >= 4) ? array[3] : string.Empty);
		string s = ((array.Length >= 5) ? array[4] : string.Empty);
		string value = ((array.Length >= 6) ? array[5] : string.Empty);
		wopiTokenContext.Restriction = ((array.Length >= 7) ? array[6] : string.Empty);
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthenticatedWopi) && SPGlobal.IsSPO)
		{
			wopiTokenContext.ApplicationId = ((array.Length >= 8) ? array[7] : string.Empty);
		}
		wopiTokenContext.Zone = SPUrlZone.Default;
		if (!string.IsNullOrEmpty(empty))
		{
			if (!Enum.TryParse<SPUrlZone>(empty, ignoreCase: true, out var result))
			{
				wopiTokenContext.Zone = SPUrlZone.Default;
			}
			else
			{
				wopiTokenContext.Zone = result;
			}
		}
		if (string.IsNullOrEmpty(wopiTokenContext.UserUniqueId) && ulong.TryParse(s, NumberStyles.HexNumber, NumberFormatInfo.InvariantInfo, out var result2))
		{
			wopiTokenContext.Permissions = (SPBasePermissions)result2;
		}
		wopiTokenContext.HasEditLicense = true;
		if (!string.IsNullOrEmpty(value) && bool.TryParse(value, out var result3))
		{
			wopiTokenContext.HasEditLicense = result3;
		}
		return wopiTokenContext;
	}

	private static void PruneTrailingSlash(StringBuilder sb)
	{
		if (sb.Length > 0 && sb[sb.Length - 1] == '/')
		{
			sb.Remove(sb.Length - 1, 1);
		}
	}

	private static string GetWOPIEndpoint(SPWeb web)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(web.Site.PrimaryUri.Scheme);
		stringBuilder.Append("://");
		stringBuilder.Append(web.Site.PrimaryUri.Host);
		if (!web.Site.PrimaryUri.IsDefaultPort)
		{
			stringBuilder.Append(":");
			stringBuilder.Append(web.Site.PrimaryUri.Port);
		}
		stringBuilder.Append(web.ServerRelativeUrl);
		PruneTrailingSlash(stringBuilder);
		string text = stringBuilder.ToString();
		ULS.SendTraceTag(4023747u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Verbose, "WOPI endpoint before encoding: {0}", text);
		text = SPHttpUtility.UrlPathEncode(text, allowHashParameter: false, encodeUnicodeCharacters: true, rfcCompliant: true) + "/_vti_bin/wopi.ashx";
		ULS.SendTraceTag(4023748u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "WOPI endpoint after encoding: {0}", text);
		return text;
	}

	internal static string GetWOPISrc(SPFile file)
	{
		return GetWOPISrc(file.Web, file.UniqueId, isFolder: false);
	}

	internal static string GetWOPISrc(SPFolder folder)
	{
		return GetWOPISrc(folder.ParentWeb, folder.UniqueId, isFolder: true);
	}

	private static string GetWOPISrc(SPWeb web, Guid uniqueId, bool isFolder)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(GetWOPIEndpoint(web));
		stringBuilder.Append('/');
		stringBuilder.Append(isFolder ? "folders/" : "files/");
		stringBuilder.Append(uniqueId.ToString("N"));
		return stringBuilder.ToString();
	}

	private static string CultureStringFromLCID(int lcid)
	{
		try
		{
			CultureInfo cultureInfo = new CultureInfo(lcid);
			return cultureInfo.Name;
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(2393985u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.High, "CultureStringFromLCID: failed to get culture string from lcid. [lcid: {0}, exception: {1}]", lcid, ex);
			return "en-us";
		}
	}

	internal static bool IsFileBlocked(HttpContext context, SPFile file)
	{
		string extension = Path.GetExtension(file.Name);
		SPWebApplication sPWebApplication = ((context != null) ? SPControl.GetContextWebApplication(context) : file.Web.Site.WebApplication);
		foreach (string blockedFileExtension in sPWebApplication.BlockedFileExtensions)
		{
			if (string.Equals(WopiOM.FixupExtension(extension), WopiOM.FixupExtension(blockedFileExtension)))
			{
				return true;
			}
		}
		return false;
	}

	internal static bool GetWopiTarget(HttpContext httpContext, out SPWeb web, out object fileOrFolderObject, out SPRegionalSettings spSettings, string itemUrl = null, SPWeb elevatedWeb = null)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPWOPIHost.GetWopiTarget()", TaggingUtilities.ReserveTag(5636571u), TaggingUtilities.ReserveTag(5636572u), TaggingUtilities.ReserveTag(5636573u));
		try
		{
			web = null;
			fileOrFolderObject = null;
			SPWeb sPWeb = elevatedWeb ?? SPContext.GetContext(httpContext).Web;
			spSettings = sPWeb.RegionalSettings;
			SPFile sPFile = null;
			SPFolder sPFolder = null;
			if (string.IsNullOrEmpty(itemUrl))
			{
				itemUrl = httpContext.Request.Params["sourcedoc"];
			}
			if (string.IsNullOrEmpty(itemUrl))
			{
				bool isFolder = false;
				if (!TryParseFileRep(httpContext.Request.Params["d"], out var _, out var webId, out var fileId, out var folderId, out isFolder))
				{
					ULS.ShipAssertTag(1643917u, ULSCat.msoulscat_WSS_WOPI, sPWeb.ID.Equals(webId), string.Format(CultureInfo.InvariantCulture, "Failed to parse file representation {0}. Current site: {1}", new object[2]
					{
						httpContext.Request.Params["d"],
						sPWeb.Url
					}));
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5636574u), "TryParseFileRep() failed. [Representation: " + httpContext.Request.Params["d"] + "]");
					return false;
				}
				if (isFolder)
				{
					sPFolder = sPWeb.GetFolder(folderId);
					fileOrFolderObject = sPFolder;
				}
				else
				{
					sPFile = sPWeb.GetFile(fileId);
					fileOrFolderObject = sPFile;
				}
			}
			else
			{
				if (itemUrl.Length > 0)
				{
					if (itemUrl.Substring(0, 1) == "{")
					{
						try
						{
							Guid uniqueId = new Guid(itemUrl);
							string serverRelativeUrlFromUniqueId = sPWeb.GetServerRelativeUrlFromUniqueId(uniqueId);
							if (serverRelativeUrlFromUniqueId != null)
							{
								itemUrl = serverRelativeUrlFromUniqueId;
							}
						}
						catch (FormatException)
						{
						}
					}
					else
					{
						Guid uniqueIdFromLinkingUrl = SPUtility.GetUniqueIdFromLinkingUrl(itemUrl);
						if (uniqueIdFromLinkingUrl != Guid.Empty)
						{
							string serverRelativeUrlFromUniqueId2 = sPWeb.GetServerRelativeUrlFromUniqueId(uniqueIdFromLinkingUrl);
							if (serverRelativeUrlFromUniqueId2 != null)
							{
								itemUrl = serverRelativeUrlFromUniqueId2;
							}
						}
						if (itemUrl.Substring(0, 1) != "/")
						{
							bool flag = false;
							Uri uri = null;
							try
							{
								uri = new Uri(itemUrl);
							}
							catch (UriFormatException)
							{
								flag = true;
							}
							if (flag || (uri != null && string.IsNullOrEmpty(uri.Scheme)))
							{
								itemUrl = sPWeb.GetServerRelativeUrlFromUrl(itemUrl);
							}
							else
							{
								int num = -1;
								num = itemUrl.IndexOf("?Web=1", StringComparison.OrdinalIgnoreCase);
								if (num != -1)
								{
									itemUrl = itemUrl.Substring(0, num);
								}
							}
						}
					}
				}
				fileOrFolderObject = sPWeb.GetFileOrFolderObject(itemUrl);
				sPFile = fileOrFolderObject as SPFile;
				sPFolder = fileOrFolderObject as SPFolder;
				if (sPFile == null && sPFolder == null)
				{
					ULS.SendTraceTag(2393986u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "GetWopiTarget: file and folder cannot be both empty.");
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5636575u), "SPFile and SPFolder object cannot both be null.");
					return false;
				}
				if (sPFile != null)
				{
					web = sPFile.Web;
				}
				else
				{
					web = sPFolder.ParentWeb;
				}
			}
			sPReliabilityMonitor.Success();
			return true;
		}
		catch (Exception ex3)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex3);
			throw;
		}
	}

	internal static bool GetWopiTargetInfo(SPShareByLinkHandler shareByLinkHandler, HttpContext httpContext, out SPWeb web, out object fileOrFolderObject, out SPRegionalSettings spSettings, out string errorMsgToDisplay)
	{
		web = null;
		fileOrFolderObject = null;
		spSettings = null;
		errorMsgToDisplay = string.Empty;
		if (shareByLinkHandler != null && shareByLinkHandler.IsShareByLinkRequest)
		{
			if (!shareByLinkHandler.IsWOPISupported)
			{
				throw new InvalidOperationException();
			}
			web = shareByLinkHandler.WebAsUser;
			fileOrFolderObject = shareByLinkHandler.FileOrFolderObject;
			return true;
		}
		return GetWopiTarget(httpContext, out web, out fileOrFolderObject, out spSettings);
	}

	private static bool ShouldRedirectToUniqueId(HttpContext httpContext, SPFile file, SPFolder folder, out string redirectUrl)
	{
		redirectUrl = string.Empty;
		if (httpContext == null)
		{
			return false;
		}
		string text = httpContext.Request.Params["sourcedoc"];
		if (string.IsNullOrEmpty(text) || IsUniqueIdRedirectSuppressed())
		{
			return false;
		}
		if (text.Length > 0 && text.Substring(0, 1) == "{")
		{
			return false;
		}
		if (file == null && folder == null)
		{
			return false;
		}
		Guid uniqueId;
		SPWeb sPWeb;
		if (file != null)
		{
			uniqueId = file.UniqueId;
			sPWeb = file.Web;
		}
		else
		{
			uniqueId = folder.UniqueId;
			sPWeb = folder.ParentWeb;
		}
		redirectUrl = httpContext.Request.Path;
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("?");
		foreach (string key in httpContext.Request.QueryString.Keys)
		{
			if (key == "sourcedoc")
			{
				stringBuilder.Append(key);
				stringBuilder.Append("=");
				stringBuilder.Append(uniqueId.ToString("B"));
			}
			else
			{
				stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(key, httpContext.Request.Params[key]));
			}
			stringBuilder.Append("&");
		}
		stringBuilder.Remove(stringBuilder.Length - 1, 1);
		redirectUrl = SPUrlUtility.CombineUrl(sPWeb.ServerRelativeUrl, redirectUrl);
		redirectUrl += stringBuilder.ToString();
		return true;
	}

	private static bool ShouldProcessWopiTarget(HttpContext httpContext, SPWeb web, SPFile file, SPFolder folder, SPWOPIAction spWopiAction, out string errorMessageToDisplay, out string redirectUrl)
	{
		errorMessageToDisplay = string.Empty;
		redirectUrl = string.Empty;
		if (file == null && folder == null)
		{
			ULS.SendTraceTag(2393987u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "ShouldProcessWopiTarget: file and folder cannot both be null.");
			return false;
		}
		if (file != null && folder != null)
		{
			ULS.SendTraceTag(2393988u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.High, "ShouldProcessWopiTarget: file and folder cannot both be set.");
			return false;
		}
		bool flag = ((file != null) ? (!IsWOPIEnabled(file, spWopiAction)) : (!IsWOPIEnabled(folder.DocumentLibrary, spWopiAction)));
		if (flag)
		{
			ULS.SendTraceTag(2369376u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "ShouldProcessWopiTarget: WOPI is not enabled for the file or list.");
			if (spWopiAction == SPWOPIAction.EmbedView || spWopiAction == SPWOPIAction.InteractivePreview || web.CurrentUser == null || web.CurrentUser.IsShareByLinkGuestUser)
			{
				ULS.SendTraceTag(2393989u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.High, "ShouldProcessWopiTarget: WOPI is disable and will fail.");
			}
			else
			{
				if (file != null)
				{
					bool pbIsAttachment = false;
					web.Request.IsAttachment(file.ServerRelativeUrl, out pbIsAttachment);
					redirectUrl = GetHomeUrlForFile(file, pbIsAttachment);
				}
				else
				{
					redirectUrl = GetHomeUrlForFolder(folder, flag);
				}
				ULS.SendTraceTag(2430026u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "ShouldProcessWopiTarget: WOPI is disabled and the request will be redirected to home url.");
			}
			return false;
		}
		if (file != null && IsFileBlocked(httpContext, file))
		{
			ULS.SendTraceTag(2393990u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.High, "ShouldProcessWopiTarget: file type is blocked. [filename: {0}]", file.Name);
			return false;
		}
		return true;
	}

	private static bool AdjustWopiTargetIfNeeded(SPWeb web, ref SPFile file, ref SPFolder folder, string ext, WopiAction wopiAction)
	{
		bool result = false;
		if (!string.IsNullOrEmpty(ext) && file != null)
		{
			ActionEntry actionEntryForDocType = WopiOM.GetActionEntryForDocType(DiscoveryActionEntries, GetWOPIZone(), wopiAction, ext, string.Empty);
			if (actionEntryForDocType != null && actionEntryForDocType.UseParent)
			{
				if (file.ParentFolder == null)
				{
					ULS.SendTraceTag(2393991u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Monitorable, "TryAdjustWopiTarget: discovery data said to use parent folder, but parent folder is null. [Action: {0}, Url: {1}]", wopiAction, SPAlternateUrl.ContextUri);
					return result;
				}
				bool pbIsAttachment = false;
				web.Request.IsAttachment(file.ServerRelativeUrl, out pbIsAttachment);
				if (pbIsAttachment)
				{
					ULS.SendTraceTag(2393992u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Monitorable, "TryAdjustWopiTarget: discovery data said to use parent folder, but we cannot do it for attachment files. [Action: {0}, Url: {1}]", wopiAction, SPAlternateUrl.ContextUri);
					return result;
				}
				folder = file.ParentFolder;
				file = null;
				result = true;
			}
		}
		return result;
	}

	private static bool AdjustActionIfNeeded(HttpContext httpContext, SPWeb web, SPFile file, SPFolder folder, string ext, string progId, ref WopiAction requestedAction)
	{
		bool result = false;
		if (file == null && folder == null)
		{
			ULS.SendTraceTag(2402130u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "TryAdjustAction: file and folder are both null. [Url {0}]", SPAlternateUrl.ContextUri);
			return result;
		}
		if (file != null && folder != null)
		{
			ULS.SendTraceTag(2402131u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Verbose, "TryAdjustAction: file and folder are both set. [Url {0}]", SPAlternateUrl.ContextUri);
		}
		if (string.IsNullOrEmpty(ext) && string.IsNullOrEmpty(progId))
		{
			ULS.SendTraceTag(2393993u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "TryAdjustAction: extension and prog id are both empty. [Url {0}]", SPAlternateUrl.ContextUri);
			return result;
		}
		if (!IsWOPIEnabled(ext, progId, requestedAction))
		{
			requestedAction = WopiAction.View;
			return true;
		}
		SPBasePermissions perms = file?.EffectiveRawPermissions ?? folder.EffectiveRawPermissions;
		bool flag = PermsValidForWrite(perms);
		bool flag2 = web.Site.ReadOnly || !flag;
		bool flag3 = file?.IsIRMed ?? folder.DocumentLibrary.IrmEnabled;
		if (flag2 || flag3)
		{
			switch (requestedAction)
			{
			case WopiAction.Edit:
			case WopiAction.EditNew:
			{
				WopiAction wopiAction = requestedAction;
				requestedAction = WopiAction.View;
				result = true;
				ULS.SendTraceTag(2402132u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "AdjustActionIfNeeded: Change action from {0} to {1} because of read-only. [site read-only: {2}, user write permission: {3}, IrmEnabled {4}, Url {5} ]", wopiAction, requestedAction, web.Site.ReadOnly, flag, flag3, SPAlternateUrl.ContextUri);
				break;
			}
			default:
				ULS.SendTraceTag(2212308u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "AdjustActionIfNeeded: Do not know how to handle non-view action when site collection is read-only or IrmEnabled. [Action: {0}, Url {1}]", requestedAction, SPAlternateUrl.ContextUri);
				break;
			case WopiAction.View:
			case WopiAction.ImagePreview:
			case WopiAction.MobileView:
			case WopiAction.EmbedView:
				break;
			}
		}
		if (requestedAction == WopiAction.View && SPMobileUtility.IsMobilePageRequest(httpContext, httpContext.Request.Browser) && IsWOPIEnabled(ext, progId, SPWOPIAction.MobileView))
		{
			requestedAction = WopiAction.MobileView;
			result = true;
		}
		return result;
	}

	internal static bool GetWOPITargetInternal(HttpContext httpContext, SPWeb web, ref object spPrimeObject, ref SPWOPIAction requestedAction, SPRegionalSettings spSettings, string restriction, out string wopiAppUrl, out string wopiFavIconUrl, out string wopiAccessToken, out long wopiAccessTokenTtl, out string errorMessageToDisplay, out string redirectUrl)
	{
		string[] allowedOrigins;
		return GetWOPITargetInternalEx(httpContext, web, ref spPrimeObject, ref requestedAction, spSettings, restriction, out wopiAppUrl, out wopiFavIconUrl, out wopiAccessToken, out wopiAccessTokenTtl, out errorMessageToDisplay, out redirectUrl, out allowedOrigins);
	}

	internal static bool GetWOPITargetInternalEx(HttpContext httpContext, SPWeb web, ref object spPrimeObject, ref SPWOPIAction requestedAction, SPRegionalSettings spSettings, string restriction, out string wopiAppUrl, out string wopiFavIconUrl, out string wopiAccessToken, out long wopiAccessTokenTtl, out string errorMessageToDisplay, out string redirectUrl, out string[] allowedOrigins)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPWOPIHost.GetWOPITargetInternalEx()", TaggingUtilities.ReserveTag(5636576u), TaggingUtilities.ReserveTag(5636577u), TaggingUtilities.ReserveTag(5636578u));
		try
		{
			if (web == null)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5636579u), "SPWeb was null.");
				throw new ArgumentNullException("web");
			}
			wopiAppUrl = string.Empty;
			wopiFavIconUrl = string.Empty;
			string text = string.Empty;
			string progId = string.Empty;
			wopiAccessToken = string.Empty;
			wopiAccessTokenTtl = 0L;
			errorMessageToDisplay = string.Empty;
			redirectUrl = string.Empty;
			allowedOrigins = null;
			SPFile file = spPrimeObject as SPFile;
			SPFolder folder = spPrimeObject as SPFolder;
			if (file == null && folder == null)
			{
				ULS.SendTraceTag(2393994u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "GetWOPITargetInternal: file and folder cannot be both null. [Action: {0}, Url {1}]", requestedAction, SPAlternateUrl.ContextUri);
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5636608u), "SPFile and SPFolder object was null.");
				return false;
			}
			if (!ShouldProcessWopiTarget(httpContext, web, file, folder, requestedAction, out errorMessageToDisplay, out redirectUrl))
			{
				if (string.IsNullOrEmpty(redirectUrl))
				{
					SPReliabilityMonitorBase.WriteStartTag(5251293u, "Number of times ShouldProcessWopiTarget() returns false, but doesn't need a redirect.");
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5636609u), "ShouldProcessWopiTarget() failed, but didn't have a redirect URL. [Filename: " + file.Name + ", Folder: " + folder.Name);
				}
				else
				{
					SPReliabilityMonitorBase.WriteStartTag(5251294u, "Number of times WOPI needs to redirect due to ShouldProcessWopiTarget() function.");
					sPReliabilityMonitor.Success();
				}
				return false;
			}
			if (ShouldRedirectToUniqueId(httpContext, file, folder, out redirectUrl))
			{
				if (string.IsNullOrEmpty(redirectUrl))
				{
					SPReliabilityMonitorBase.WriteStartTag(5251295u, "Number of times ShouldRedirectToUniqueId() returns false, but doesn't need a redirect.");
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5636610u), "ShouldRedirectToUniqueId() failed, but didn't have a redirect URL. [Filename: " + file.Name + ", Folder: " + folder.Name);
				}
				else
				{
					SPReliabilityMonitorBase.WriteStartTag(5251296u, "Number of times WOPI needs to redirect due to ShouldRedirectToUniqueId() function.");
					sPReliabilityMonitor.Success();
				}
				return false;
			}
			if (file != null)
			{
				text = Path.GetExtension(file.Name);
			}
			else
			{
				progId = folder.ProgID;
				FixUpProgId(ref progId, requestedAction);
			}
			WopiAction requestedAction2 = GetWopiAction(text, progId, requestedAction);
			if (AdjustWopiTargetIfNeeded(web, ref file, ref folder, text, requestedAction2))
			{
				text = string.Empty;
				progId = string.Empty;
				if (file != null)
				{
					text = Path.GetExtension(file.Name);
				}
				else
				{
					if (folder == null)
					{
						ULS.SendTraceTag(2393996u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.High, "GetWOPITargetInternal: file and folder are both null after adjusting target. [Action: {0}, Url {1}]", requestedAction2, SPAlternateUrl.ContextUri);
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5636611u), string.Concat("SPFile or SPFolder are both null after adjusting the WOPI target. [Action: ", requestedAction2, ", URL: ", SPAlternateUrl.ContextUri));
						return false;
					}
					progId = folder.ProgID;
					FixUpProgId(ref progId, requestedAction);
				}
			}
			SPBasePermissions effectiveRawPermissions;
			if (file != null)
			{
				try
				{
					effectiveRawPermissions = file.EffectiveRawPermissions;
				}
				catch (Exception ex)
				{
					if (ex is ThreadAbortException)
					{
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5846601u), "SPFile.EffectiveRawPermissions threw a TheadAbortException because GetSecurityInfo() got an access denied. [Exception: " + ex.ToString() + "]");
					}
					else
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5846602u), "SPFile.EffectiveRawPermissions threw an exception. [Exception: " + ex.ToString() + "]");
					}
					throw;
				}
			}
			else
			{
				try
				{
					effectiveRawPermissions = folder.EffectiveRawPermissions;
				}
				catch (Exception ex2)
				{
					if (ex2 is ThreadAbortException)
					{
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5846603u), "SPFolder.EffectiveRawPermissions threw a TheadAbortException because GetSecurityInfo() got an access denied. [Exception: " + ex2.ToString() + "]");
					}
					else
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5846604u), "SPFolder.EffectiveRawPermissions threw an exception. [Exception: " + ex2.ToString() + "]");
					}
					throw;
				}
			}
			if (!PermsValidForRead(effectiveRawPermissions))
			{
				ULS.SendTraceTag(2483476u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "GetWOPITargetInternal: no read permission, so handle UnauthorizedAccessException");
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5636612u), "No read permissions. Redirecting to Access Denied page.");
				SPUtility.HandleAccessDenied(httpContext);
				return false;
			}
			AdjustActionIfNeeded(httpContext, web, file, folder, text, progId, ref requestedAction2);
			TryGetSPWopiAction(requestedAction2, out requestedAction);
			SPUtility.SetThreadCulture(web);
			int lCID = Thread.CurrentThread.CurrentUICulture.LCID;
			int lcid = lCID;
			if (spSettings != null)
			{
				lcid = (int)spSettings.LocaleId;
			}
			WopiUrlData wopiUrlData = new WopiUrlData();
			wopiUrlData.Extension = text;
			wopiUrlData.ProgId = progId;
			wopiUrlData.UiCulture = CultureStringFromLCID(lCID);
			wopiUrlData.DataCulture = CultureStringFromLCID(lcid);
			wopiUrlData.Zone = GetWOPIZone();
			wopiUrlData.Action = requestedAction2;
			wopiUrlData.SessionContext = GetSessionContext(httpContext, web.Site);
			if (SPWOPIHostUtility.IsYammerPanelSupported(file) && SPWOPIHostUtility.IsYammerPanelEnabled(requestedAction, xMessaging: true))
			{
				SPWOPIHostUtility.AppendToSessionContext(wopiUrlData, "YammerEnabled", "1");
			}
			if (file != null)
			{
				wopiUrlData.WopiSrc = GetWOPISrc(file);
			}
			else
			{
				wopiUrlData.WopiSrc = GetWOPISrc(folder);
			}
			bool flag = folder != null;
			string text2 = (flag ? SPFileUrlRedirectManager.Local.GetProofKeyIdForFolder(progId) : SPFileUrlRedirectManager.Local.GetProofKeyIdForFile(WopiOM.FixupExtension(text)));
			if (string.IsNullOrEmpty(text2))
			{
				ULS.SendTraceWithCallStackTag(1967362u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "Exiting GetWOPITargetInternal Early - Could not find ProofKeyId for {0} with {1} '{2}'", flag ? ("folder " + folder.Name) : ("file " + file.Name), flag ? "progId" : "extension", flag ? progId : WopiOM.FixupExtension(text));
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5636613u), "proofKeyId is null or empty.");
				return false;
			}
			if (file != null)
			{
				wopiUrlData.AccessToken = GetAccessToken(file, text2, web.Site.Zone, restriction, out wopiAccessTokenTtl);
			}
			else
			{
				wopiUrlData.AccessToken = GetAccessToken(folder, text2, web.Site.Zone, restriction, out wopiAccessTokenTtl);
			}
			wopiUrlData.AccessTokenTtl = wopiAccessTokenTtl;
			wopiAccessToken = wopiUrlData.AccessToken;
			if (httpContext != null)
			{
				wopiUrlData.WacDataList = WopiOM.ParseWacDataList(httpContext.Request.QueryString, wopiUrlData.Action);
			}
			wopiAppUrl = WopiOM.GenerateWacUrl(DiscoveryActionEntries, wopiUrlData, out var actionEntry, withAccessToken: false);
			if (string.IsNullOrEmpty(wopiAppUrl) || actionEntry == null)
			{
				ULS.SendTraceWithCallStackTag(1967363u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "Exiting GetWOPITargetInternal Early - GenerateWacUrl failed to produce a URL/actionEntry for {0} with {1} '{2}'", flag ? ("folder " + folder.Name) : ("file " + file.Name), flag ? "progId" : "extension", flag ? progId : WopiOM.FixupExtension(text));
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5636614u), "GenerateWacUrl() failed to generate a URL or action entry.");
				return false;
			}
			allowedOrigins = GetViewEditActionOrigins(DiscoveryActionEntries, text, wopiAppUrl);
			if (allowedOrigins.Length == 0 || string.IsNullOrEmpty(allowedOrigins[0]))
			{
				ULS.SendTraceWithCallStackTag(4863948u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "GetViewEditActionOrigins - failed to produce any valid origin for {0} with {1} '{2}'", "file " + file.Name, "extension", WopiOM.FixupExtension(text));
			}
			if (web.Site.CompatibilityLevel >= 15)
			{
				wopiAppUrl = string.Format(CultureInfo.InvariantCulture, "{0}&{1}={2}", new object[3] { wopiAppUrl, "wdEnableRoaming", "1" });
			}
			wopiFavIconUrl = actionEntry.FavIconUrl;
			string text3 = "WOPI App";
			if (!string.IsNullOrEmpty(actionEntry.App))
			{
				text3 = string.Format(CultureInfo.InvariantCulture, "{0} ({1})", new object[2] { text3, actionEntry.App });
			}
			if (file != null)
			{
				if (file.Item != null)
				{
					SPWOPIHostUtility.AuditOpen(file.Item, text3);
				}
				else if (SPContext.Current != null && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SPX_GU30))
				{
					SPWOPIHostUtility.AuditOpen(file, text3);
				}
			}
			else if (folder.Item != null)
			{
				SPWOPIHostUtility.AuditOpen(folder.Item, text3);
			}
			else if (SPContext.Current != null && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SPX_GU30))
			{
				SPWOPIHostUtility.AuditOpen(folder, text3);
			}
			sPReliabilityMonitor.Success();
			return true;
		}
		catch (Exception ex3)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex3);
			throw;
		}
	}

	internal static void GetQuerySignature(SPFile spFile, out string querySignature, out long accessTokenTtl)
	{
		StringBuilder stringBuilder = new StringBuilder();
		string wOPISrc = GetWOPISrc(spFile);
		string extension = Path.GetExtension(spFile.Name);
		string proofKeyIdForFile = SPFileUrlRedirectManager.Local.GetProofKeyIdForFile(WopiOM.FixupExtension(extension));
		long ttl;
		string accessToken = GetAccessToken(spFile, proofKeyIdForFile, spFile.Web.Site.Zone, "", out ttl);
		stringBuilder.AppendFormat("{0}={1}", "WopiSrc", wOPISrc);
		stringBuilder.AppendFormat("&{0}={1}", "access_token", accessToken);
		stringBuilder.AppendFormat("&{0}={1}", "access_token_ttl", ttl);
		accessTokenTtl = ttl;
		querySignature = stringBuilder.ToString();
	}

	private static string[] GetViewEditActionOrigins(List<ActionEntry> discoveries, string extension, string wopiappurl)
	{
		WopiAction[] array = new WopiAction[3]
		{
			WopiAction.View,
			WopiAction.Edit,
			WopiAction.EditNew
		};
		List<string> list = new List<string>();
		if (!string.IsNullOrEmpty(wopiappurl))
		{
			string components = new Uri(wopiappurl).GetComponents(UriComponents.SchemeAndServer, UriFormat.Unescaped);
			list.Add(components);
		}
		if (!string.IsNullOrEmpty(extension))
		{
			WopiAction[] array2 = array;
			foreach (WopiAction wopiAction in array2)
			{
				ActionEntry actionEntryForDocType = WopiOM.GetActionEntryForDocType(discoveries, GetWOPIZone(), wopiAction, extension, string.Empty);
				if (actionEntryForDocType != null && actionEntryForDocType.UrlSrc != null)
				{
					string components2 = new Uri(actionEntryForDocType.UrlSrc).GetComponents(UriComponents.SchemeAndServer, UriFormat.Unescaped);
					if (!list.Contains(components2))
					{
						list.Add(components2);
					}
				}
			}
		}
		return list.ToArray();
	}

	internal static string GetFrameUrl(SPListItem item, SPWOPIAction action)
	{
		if (item.File != null)
		{
			return GetFrameUrl(item.File, action);
		}
		if (item.Folder != null)
		{
			return GetFrameUrl(item.Folder, action);
		}
		ULS.SendTraceTag(2393998u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "GetFrameUrl - Could not find file or folder for list item {0}", item.ServerRedirectedUrl);
		return string.Empty;
	}

	internal static string GetFrameUrl(SPFile file, SPWOPIAction action)
	{
		if (file.Web.CurrentUser != null && file.Web.CurrentUser.IsShareByLinkGuestUser)
		{
			return GetFrameUrlForShareByLink(file, action, SPShareByLinkHelper.GetLinkType(file.Web.CurrentUser));
		}
		if (!IsWOPIEnabled(file, action))
		{
			return string.Empty;
		}
		string itemFullUrl = SPUrlUtility.CombineUrl(file.Web.ServerRelativeUrl, file.Url);
		if (file.UniqueId != Guid.Empty)
		{
			return GetFrameUrl(file.Web.Url, file.UniqueId, action);
		}
		return GetFrameUrl(file.Web.Url, itemFullUrl, action);
	}

	internal static string GetFrameUrl(SPFolder folder, SPWOPIAction action)
	{
		if (folder.ParentWeb.CurrentUser != null && folder.ParentWeb.CurrentUser.IsShareByLinkGuestUser)
		{
			return GetFrameUrlForShareByLink(folder, action, SPShareByLinkHelper.GetLinkType(folder.ParentWeb.CurrentUser));
		}
		if (!IsWOPIEnabled(folder, action))
		{
			return string.Empty;
		}
		string itemFullUrl = SPUrlUtility.CombineUrl(folder.ParentWeb.ServerRelativeUrl, folder.Url);
		if (folder.UniqueId != Guid.Empty)
		{
			return GetFrameUrl(folder.ParentWeb.Url, folder.UniqueId, action);
		}
		return GetFrameUrl(folder.ParentWeb.Url, itemFullUrl, action);
	}

	private static bool IsUniqueIdRedirectSuppressed()
	{
		if (HttpContext.Current.Request != null && HttpContext.Current.Request.Headers["NoUniqueIdRedirect"] == "1")
		{
			return true;
		}
		return false;
	}

	internal static void SuppressUniqueIdRedirect(bool bSuppress)
	{
		if (HttpContext.Current.Request == null)
		{
			throw new NotSupportedException();
		}
		if (bSuppress)
		{
			HttpContext.Current.Request.Headers["NoUniqueIdRedirect"] = "1";
		}
		else
		{
			HttpContext.Current.Request.Headers["NoUniqueIdRedirect"] = null;
		}
	}

	private static string GetFrameUrlForShareByLink(SPFile file, SPWOPIAction action, SPShareByLinkHelper.SharingType type)
	{
		if (!_actionReverseMap.ContainsKey(action))
		{
			return string.Empty;
		}
		Uri uri = SPShareByLinkHelper.FormWOPILink(file.Web, isFolder: false, file.UniqueId, action, type);
		if (uri == null)
		{
			return string.Empty;
		}
		return uri.AbsoluteUri;
	}

	private static string GetFrameUrlForShareByLink(SPFolder folder, SPWOPIAction action, SPShareByLinkHelper.SharingType type)
	{
		if (!_actionReverseMap.ContainsKey(action))
		{
			return string.Empty;
		}
		Uri uri = SPShareByLinkHelper.FormWOPILink(folder.ParentWeb, isFolder: false, folder.UniqueId, action, type);
		if (uri == null)
		{
			return string.Empty;
		}
		return uri.AbsoluteUri;
	}

	internal static SPWOPIAction GetWOPIActionFromUrl(Uri url)
	{
		string text = (string.IsNullOrEmpty(url.Query) ? null : HttpUtility.ParseQueryString(url.Query)["action"]);
		if (string.IsNullOrEmpty(text) || !_actionMap.TryGetValue(text, out var value))
		{
			return SPWOPIAction.View;
		}
		return value;
	}

	internal static string AppendWOPIActionToUrl(string url, SPWOPIAction action)
	{
		StringBuilder stringBuilder = new StringBuilder(url);
		stringBuilder.Append("&");
		stringBuilder.Append("action");
		stringBuilder.Append("=");
		stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(_actionReverseMap[action]));
		return stringBuilder.ToString();
	}

	internal static string GetFrameUrl(string webUrl, string itemFullUrl, SPWOPIAction action)
	{
		return GetFrameUrlCore(webUrl, "sourcedoc=" + SPHttpUtility.UrlKeyValueEncode(itemFullUrl), action);
	}

	internal static string GetFrameUrl(string webUrl, Guid uniqueId, SPWOPIAction action)
	{
		return GetFrameUrlCore(webUrl, "sourcedoc=" + uniqueId.ToString("B"), action);
	}

	internal static string GetFrameUrlWithFileRep(string webUrl, string fileRep, SPWOPIAction action)
	{
		return GetFrameUrlCore(webUrl, "d=" + SPHttpUtility.UrlKeyValueEncode(fileRep), action);
	}

	private static string GetFrameUrlCore(string webUrl, string docParamValue, SPWOPIAction action)
	{
		if (!_actionReverseMap.ContainsKey(action))
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(webUrl);
		stringBuilder.Append("/" + SPUtility.ContextLayoutsFolder + "/");
		stringBuilder.Append("WopiFrame.aspx?");
		stringBuilder.Append(docParamValue);
		stringBuilder.Append("&");
		stringBuilder.Append("action");
		stringBuilder.Append("=");
		stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(_actionReverseMap[action]));
		return stringBuilder.ToString();
	}

	internal static string GetCreateNewDocumentUrl(string progId)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("/" + SPUtility.ContextLayoutsFolder + "/");
		stringBuilder.Append("CreateNewDocument.aspx?");
		stringBuilder.Append("id");
		stringBuilder.Append("=");
		stringBuilder.Append("|0");
		if (!string.IsNullOrEmpty(progId))
		{
			stringBuilder.Append("&");
			stringBuilder.Append("progid");
			stringBuilder.Append("=");
			stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(progId));
		}
		return stringBuilder.ToString();
	}

	private static string GetFrameRedirUrl(SPWOPIAction action)
	{
		return GetFrameRedirUrl(action, "|1");
	}

	internal static string GetFrameRedirUrl(SPWOPIAction action, string frameItemId, bool addLayoutsVersionUrl = true)
	{
		if (!_actionReverseMap.ContainsKey(action))
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder();
		if (addLayoutsVersionUrl)
		{
			stringBuilder.Append("/" + SPUtility.ContextLayoutsFolder + "/");
		}
		stringBuilder.Append("WopiFrame.aspx?");
		stringBuilder.Append("sourcedoc");
		stringBuilder.Append("=");
		stringBuilder.Append(frameItemId);
		stringBuilder.Append("&");
		stringBuilder.Append("action");
		stringBuilder.Append("=");
		stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(_actionReverseMap[action]));
		return stringBuilder.ToString();
	}

	internal static string GetFrameUrlForECB(string ext, string progId, SPWOPIAction action)
	{
		if (!_actionReverseMap.ContainsKey(action))
		{
			return string.Empty;
		}
		if (!IsWOPIEnabled(ext, progId, action))
		{
			return string.Empty;
		}
		return string.Format(CultureInfo.InvariantCulture, "{0}/{1}/{2}?{3}={4}&{5}={6}&{7}", "{SiteUrl}", SPUtility.ContextLayoutsFolder, "WopiFrame.aspx", "sourcedoc", "{ItemUrl}", "action", SPHttpUtility.UrlKeyValueEncode(_actionReverseMap[action]), "source={Source}");
	}

	internal static string TryGetFrameUrl(string webUrl, string itemFullUrl, Guid uniqueId, string progId, SPWOPIAction action)
	{
		string text = string.Empty;
		if (string.IsNullOrEmpty(progId))
		{
			text = SPUtility.GetUrlLeafExtension(itemFullUrl);
			if (string.IsNullOrEmpty(text))
			{
				return string.Empty;
			}
		}
		if (IsWOPIEnabled(text, progId, action))
		{
			if (uniqueId != Guid.Empty)
			{
				return GetFrameUrl(webUrl, uniqueId, action);
			}
			return GetFrameUrl(webUrl, itemFullUrl, action);
		}
		return string.Empty;
	}

	internal static string GetFormsLink(SPFile file)
	{
		return ((ISPShareableByLinkObject)file).ShareByLink(isReadWrite: true, SPShareByLinkHelper.SharingType.Forms);
	}

	internal static void RevokeFormsLink(SPFile file)
	{
		((ISPShareableByLinkObject)file).UnshareLink(isReadWrite: true, SPShareByLinkHelper.SharingType.Forms);
	}

	internal static string GetWOPIRedirectUrl(string extension, string progId, SPTypeOfRedirect redirect)
	{
		if (string.IsNullOrEmpty(extension) && string.IsNullOrEmpty(progId))
		{
			return string.Empty;
		}
		if (!SPFileUrlRedirectManager.HasWopiBinding())
		{
			return string.Empty;
		}
		List<ActionEntry> discoveryActionEntries = DiscoveryActionEntries;
		WopiZone wOPIZone = GetWOPIZone();
		if (redirect == SPTypeOfRedirect.GetCreateRedirect)
		{
			ActionEntry actionEntryForDocType = WopiOM.GetActionEntryForDocType(discoveryActionEntries, wOPIZone, WopiAction.EditNew, extension, progId);
			if (actionEntryForDocType == null)
			{
				return string.Empty;
			}
			if (!IsWOPIEnabled(extension, progId, actionEntryForDocType.Action))
			{
				return string.Empty;
			}
			return GetWOPICreateUrl(extension, progId);
		}
		if (WopiOM.GetDefaultActionForExtension(discoveryActionEntries, wOPIZone, extension, progId) == WopiAction.Invalid)
		{
			return string.Empty;
		}
		return GetWOPIRedirectUrl(extension, progId, SPWOPIAction.Default);
	}

	internal static string GetWOPICreateUrl(string extension, string progId)
	{
		if (string.IsNullOrEmpty(extension) && string.IsNullOrEmpty(progId))
		{
			return string.Empty;
		}
		if (!SPFileUrlRedirectManager.HasWopiBinding())
		{
			return string.Empty;
		}
		return GetCreateNewDocumentUrl(progId);
	}

	internal static string GetWOPIRedirectUrl(string extension, string progId, SPWOPIAction spWopiAction)
	{
		if (string.IsNullOrEmpty(extension) && string.IsNullOrEmpty(progId))
		{
			return string.Empty;
		}
		if (!SPFileUrlRedirectManager.HasWopiBinding())
		{
			return string.Empty;
		}
		if (!IsWOPIEnabled(extension, progId, spWopiAction))
		{
			return string.Empty;
		}
		return GetFrameRedirUrl(spWopiAction);
	}

	internal static string GetWOPISignInUrl(string webUrl, string guestAccessUrl)
	{
		try
		{
			if (string.IsNullOrEmpty(webUrl) || string.IsNullOrEmpty(guestAccessUrl) || SPUtility.UrlSubsumes(new Uri(guestAccessUrl), new Uri(webUrl), caseSensitive: false) == -1)
			{
				ULS.SendTraceTag(4838999u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPWOPIHost.GetWOPISignInUrl: Invalid arguments. WebUrl: '{0}'; GuestAccessUrl: '{1}'", webUrl, guestAccessUrl);
				return string.Empty;
			}
		}
		catch (UriFormatException ex)
		{
			ULS.SendTraceTag(4839000u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPWOPIHost.GetWOPISignInUrl: Caught an exception while checking if '{0}' subsumes '{1}': {2}", webUrl, guestAccessUrl, ex);
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder();
		string additionalNodes = SPUrlUtility.CombineUrl(SPUtility.ContextLayoutsFolder, "SignInRedirector.aspx");
		stringBuilder.Append(SPUrlUtility.CombineUrl(webUrl, additionalNodes));
		stringBuilder.Append("?" + SPHttpUtility.UrlKeyValueEncode("RedirectUrl", guestAccessUrl));
		return stringBuilder.ToString();
	}

	internal static WopiZone GetWOPIZone()
	{
		if (SPFileUrlRedirectManager.Local == null)
		{
			return WopiZone.Invalid;
		}
		return SPFileUrlRedirectManager.Local.WOPIZone;
	}

	private static string GetSessionContext(HttpContext httpContext, SPSite site)
	{
		HttpCookie httpCookie = httpContext?.Request.Cookies["WOPISessionContext"];
		string keyOrValueToDecode = ((httpCookie == null || site.CompatibilityLevel < 15) ? string.Empty : httpCookie.Value);
		return SPHttpUtility.UrlKeyValueDecode(keyOrValueToDecode);
	}

	internal static SPWOPIAction GetSPWopiAction(HttpContext context)
	{
		string text = context.Request.Params["action"];
		if (string.IsNullOrEmpty(text) || !_actionMap.TryGetValue(text, out var value))
		{
			return SPWOPIAction.View;
		}
		return value;
	}

	internal static bool TryGetSPWopiAction(WopiAction wopiAction, out SPWOPIAction spWOPIAction)
	{
		spWOPIAction = SPWOPIAction.Default;
		string value = string.Empty;
		if (WopiOM.ReverseActionMap.TryGetValue(wopiAction, out value))
		{
			return _actionMap.TryGetValue(value, out spWOPIAction);
		}
		return false;
	}

	private static bool IsSuppressed(string extOrProgId, WopiAction action)
	{
		if (!WopiOM.ReverseActionMap.TryGetValue(action, out var value))
		{
			return false;
		}
		return SPWOPISuppressionSettingCollection.GetWOPISuppressionSetting(extOrProgId, value) != null;
	}

	internal static WopiAction GetWopiAction(string extension, string progId, SPWOPIAction spWopiAction, WopiAction defaultWopiAction = WopiAction.View)
	{
		WopiAction wopiAction = WopiAction.Invalid;
		if (TryConvertWopiAction(extension, progId, spWopiAction, out wopiAction))
		{
			return wopiAction;
		}
		return defaultWopiAction;
	}

	internal static bool TryConvertWopiAction(string extension, string progId, SPWOPIAction spWopiAction, out WopiAction wopiAction)
	{
		wopiAction = WopiAction.Invalid;
		if (spWopiAction == SPWOPIAction.Default)
		{
			WopiZone wOPIZone = GetWOPIZone();
			wopiAction = WopiOM.GetDefaultActionForExtension(DiscoveryActionEntries, wOPIZone, extension, progId);
			return true;
		}
		if (!_actionReverseMap.TryGetValue(spWopiAction, out var value))
		{
			return false;
		}
		if (WopiOM.ActionMap.TryGetValue(value, out wopiAction))
		{
			return true;
		}
		return false;
	}

	internal static bool IsWOPIEnabled(SPWeb web)
	{
		if (web == null)
		{
			ULS.SendTraceWithCallStackTag(2430027u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "web should not be null.");
			return false;
		}
		if (!web.Site.WebApplication.UseClaimsAuthentication)
		{
			ULS.SendTraceTag(2430028u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Verbose, "WOPI is disabled because claims authentication is not used.");
			return false;
		}
		if (!SPFileUrlRedirectManager.HasWopiBinding())
		{
			ULS.SendTraceTag(2430029u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Verbose, "WOPI is disabled because no discovery data are found.");
			return false;
		}
		return true;
	}

	internal static bool IsWOPIEnabled(SPList list)
	{
		if (list == null)
		{
			ULS.SendTraceWithCallStackTag(2430030u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "List should not be null.");
			return false;
		}
		SPWeb parentWeb = list.ParentWeb;
		if (!IsWOPIEnabled(parentWeb))
		{
			return false;
		}
		if (list.IrmEnabled)
		{
			if (SPUtility.ContextCompatibilityLevel < 15)
			{
				ULS.SendTraceTag(2369377u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "IsWOPIEnabled: false - WAC is disabled in IRM protected Document Libraries in O14 and earlier");
				return false;
			}
			if (IsWacDisabledDueToIrm(list))
			{
				ULS.SendTraceTag(2369378u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "IsWOPIEnabled: false - WAC is disabled in this particular IRM protected Document Library");
				return false;
			}
		}
		return true;
	}

	internal static bool IsWOPIEnabled(SPList list, SPWOPIAction spWopiAction)
	{
		if (!IsWOPIEnabled(list))
		{
			return false;
		}
		if (list.IrmEnabled && (SPWOPIAction.Edit == spWopiAction || SPWOPIAction.EditNew == spWopiAction))
		{
			ULS.SendTraceTag(2430031u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "IsWOPIEnabled: false - WAC is not supported for editing in this IRM protected Document Library");
			return false;
		}
		return true;
	}

	private static bool IsWOPIEnabled(SPFolder folder, SPWOPIAction spWopiAction)
	{
		if (folder == null)
		{
			return false;
		}
		if (!IsWOPIEnabled(folder.DocumentLibrary, spWopiAction))
		{
			return false;
		}
		string progId = folder.ProgID;
		FixUpProgId(ref progId, spWopiAction);
		return IsWOPIEnabled(string.Empty, progId, spWopiAction, IsShareByLinkGuestUser(folder.ParentWeb));
	}

	internal static bool IsWOPIEnabled(SPFile file)
	{
		if (file == null)
		{
			ULS.SendTraceWithCallStackTag(8943776u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "File should not be null.");
			return false;
		}
		SPList sPList = file.DocumentLibrary ?? file.GetContainingList();
		if (sPList == null)
		{
			ULS.SendTraceWithCallStackTag(8943777u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "containingList should not be null.");
			return false;
		}
		SPWeb parentWeb = sPList.ParentWeb;
		if (!IsWOPIEnabled(parentWeb))
		{
			return false;
		}
		if (file.IsIRMed)
		{
			if (SPUtility.ContextCompatibilityLevel < 15)
			{
				ULS.SendTraceTag(8943778u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "IsWOPIEnabled: false - WAC is disabled in IRM protected files in O14 and earlier");
				return false;
			}
			if (IsWacDisabledDueToIrm(file))
			{
				ULS.SendTraceTag(8943779u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "IsWOPIEnabled: false - WAC is disabled in this particular IRM protected file");
				return false;
			}
		}
		return true;
	}

	private static bool IsWOPIEnabled(SPFile file, SPWOPIAction spWopiAction)
	{
		if (file == null)
		{
			return false;
		}
		if (!IsWOPIEnabled(file))
		{
			return false;
		}
		if (file.IsIRMed && (SPWOPIAction.Edit == spWopiAction || SPWOPIAction.EditNew == spWopiAction))
		{
			ULS.SendTraceTag(8943808u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "IsWOPIEnabled: false - WAC is not supported for editing in this IRM protected file");
			return false;
		}
		return IsWOPIEnabled(Path.GetExtension(file.Name), string.Empty, spWopiAction, IsShareByLinkGuestUser(file.Web));
	}

	internal static bool IsWOPIEnabled(string extension, string progId, SPWOPIAction spWopiAction, bool isShareByLinkRequest = false)
	{
		if (!TryConvertWopiAction(extension, progId, spWopiAction, out var wopiAction))
		{
			ULS.SendTraceTag(1876962u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Verbose, "Failed to convert SPWOPIaction {0} for extension {1}, progid {2}", _actionReverseMap.ContainsKey(spWopiAction) ? _actionReverseMap[spWopiAction] : "Invalid", extension, progId);
			return false;
		}
		return IsWOPIEnabled(extension, progId, wopiAction, isShareByLinkRequest);
	}

	internal static bool IsWOPIEnabled(string extension, string progId, WopiAction wopiAction, bool isShareByLinkRequest = false)
	{
		if (!SPFileUrlRedirectManager.HasWopiBinding())
		{
			return false;
		}
		if ((string.IsNullOrEmpty(extension) && string.IsNullOrEmpty(progId)) || wopiAction == WopiAction.Invalid)
		{
			return false;
		}
		if ((IsSuppressed(extension, wopiAction) || IsSuppressed(progId, wopiAction)) && !isShareByLinkRequest)
		{
			return false;
		}
		WopiZone wOPIZone = GetWOPIZone();
		if (DiscoveryActionEntries.Find(ActionEntry.FindActionEntry(string.Empty, wOPIZone, wopiAction, extension, progId, WopiCapability.Invalid)) == null)
		{
			return false;
		}
		return true;
	}

	private static bool TryParseFileRep(string representation, out Guid siteId, out Guid webId, out Guid fileId, out Guid folderId, out bool isFolder)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPWOPIHost.TryParseFileRep()", TaggingUtilities.ReserveTag(5636615u), TaggingUtilities.ReserveTag(5636616u), TaggingUtilities.ReserveTag(5636617u));
		try
		{
			string text = SPHttpUtility.UrlKeyValueDecode(representation);
			siteId = Guid.Empty;
			webId = Guid.Empty;
			fileId = Guid.Empty;
			folderId = Guid.Empty;
			isFolder = false;
			if (string.IsNullOrEmpty(text))
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5636618u), "Decoded URL from representation is null or empty. [Representation: " + representation + "]");
				return false;
			}
			if (text.Length != 100)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5636619u), "Decoded URL length is incorrect. [Decoded URL: " + text + "]");
				return false;
			}
			isFolder = false;
			string empty = string.Empty;
			if (text.StartsWith("O", StringComparison.OrdinalIgnoreCase))
			{
				isFolder = true;
				empty = text.Substring("O".Length);
			}
			else
			{
				if (!text.StartsWith("F", StringComparison.OrdinalIgnoreCase))
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5636620u), "Parsing function only works for files or folders. [Decoded URL: " + text + "]");
					return false;
				}
				isFolder = false;
				empty = text.Substring("F".Length);
			}
			Guid[] array = new Guid[3];
			for (int i = 0; i < array.Length; i++)
			{
				int num = empty.IndexOf('m');
				if (num != 32)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5636621u), "GUID is malformed; not 32 characters long. [Suffix string: " + empty + "]");
					return false;
				}
				string text2 = empty.Substring(0, num);
				try
				{
					ref Guid reference = ref array[i];
					reference = new Guid(text2);
				}
				catch (FormatException)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5636622u), "GUID is bad. [GUID string: " + text2 + "]");
					return false;
				}
				empty = empty.Substring(num + 1);
			}
			siteId = array[0];
			webId = array[1];
			if (isFolder)
			{
				folderId = array[2];
			}
			else
			{
				fileId = array[2];
			}
			sPReliabilityMonitor.Success();
			return true;
		}
		catch (Exception ex2)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex2);
			throw;
		}
	}

	internal static string GetHostRestUrl(SPFile file)
	{
		if (file == null)
		{
			return string.Empty;
		}
		if (!IsWOPIEnabled(file, SPWOPIAction.Rest))
		{
			return string.Empty;
		}
		string urlToEncode = SPUrlUtility.CombineUrl(SPUrlUtility.CombineUrl(file.Web.Url, "_vti_bin/ExcelRest.aspx"), file.Url);
		return SPHttpUtility.UrlPathEncode(urlToEncode, allowHashParameter: true, encodeUnicodeCharacters: true);
	}

	internal static bool TryCreateProxyRequest(HttpContext context, string url, string accessToken, long accessTokenTtl, out HttpWebRequest proxyRequest)
	{
		proxyRequest = null;
		string text = context.Request.Params["framemode"] ?? string.Empty;
		if (text.Equals("proxy", StringComparison.OrdinalIgnoreCase))
		{
			proxyRequest = WopiOM.CreateProxyRequest(context, url, accessToken, accessTokenTtl);
		}
		if (proxyRequest != null)
		{
			SetProxyRequestTimeout(proxyRequest);
			if (SPMonitoredScope.Current != null)
			{
				proxyRequest.Headers["X-CorrelationId"] = SPMonitoredScope.Current.Id.ToString();
			}
		}
		return proxyRequest != null;
	}

	internal static void SetProxyRequestTimeout(WebRequest request)
	{
		int proxyRequestTimeout = GetProxyRequestTimeout();
		if (proxyRequestTimeout > 0)
		{
			request.Timeout = proxyRequestTimeout;
			ULS.SendTraceTag(8230724u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Verbose, "SPWopiHost.SetProxyRequestTimeout: Setting proxy request timeout to: {0}", proxyRequestTimeout);
		}
	}

	private static int GetProxyRequestTimeout()
	{
		return (SPFarm.Local.Properties["WopiProxyRequestTimeout"] as int?) ?? 0;
	}

	internal static bool TryGetObjectInfo(object fileOrFolderObject, out SPWeb web, out string itemUrl, out string itemName)
	{
		web = null;
		itemUrl = string.Empty;
		itemName = string.Empty;
		SPFile sPFile = fileOrFolderObject as SPFile;
		SPFolder sPFolder = fileOrFolderObject as SPFolder;
		if (sPFile == null && sPFolder == null)
		{
			return false;
		}
		if (sPFile != null)
		{
			web = sPFile.Web;
			itemUrl = sPFile.Url;
			itemName = sPFile.Name;
		}
		else
		{
			web = sPFolder.ParentWeb;
			itemUrl = sPFolder.Url;
			itemName = sPFolder.Name;
		}
		return true;
	}

	private static bool IsShareByLinkGuestUser(SPWeb web)
	{
		if (web == null || web.CurrentUser == null)
		{
			return false;
		}
		return web.CurrentUser.IsShareByLinkGuestUser;
	}

	private static void FixUpProgId(ref string progId, SPWOPIAction action)
	{
		if (action == SPWOPIAction.LegacyWebService)
		{
			progId = "Excel.LegacyWebService";
		}
		if (string.IsNullOrEmpty(progId))
		{
			progId = "OneNote.Notebook";
		}
	}

	internal static string GetHomeUrlForFile(SPFile file, bool isAttachment)
	{
		SPWeb web = file.Web;
		string empty = string.Empty;
		SPList sPList = file.DocumentLibrary ?? file.GetContainingList();
		if (sPList == null)
		{
			ULS.SendTraceTag(2394000u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.High, "GetHomeUrlForFile: No containing SPList for file {0}", SPAlternateUrl.ContextUri);
			return string.Empty;
		}
		if (web.SiteAssetsLibrary != null && sPList.ID == web.SiteAssetsLibrary.ID)
		{
			empty = web.ServerRelativeUrl;
		}
		else
		{
			empty = sPList.DefaultViewUrl;
			if (file.ParentFolder != sPList.RootFolder && !isAttachment)
			{
				empty = SPUtilityInternal.AppendQueryStringParameterToUrl(empty, "RootFolder", file.ParentFolder.ServerRelativeUrl);
			}
		}
		return empty;
	}

	internal static string GetHomeUrlForFolder(SPFolder folder, bool bBindingFail = false)
	{
		SPWeb parentWeb = folder.ParentWeb;
		string empty = string.Empty;
		if (folder.DocumentLibrary == null)
		{
			ULS.SendTraceTag(2394001u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "TryGetRedirectUrlForFolder: No DocumentLibrary for folder {0}", SPAlternateUrl.ContextUri);
			return string.Empty;
		}
		if (!bBindingFail && parentWeb.SiteAssetsLibrary != null && folder.DocumentLibrary.ID == parentWeb.SiteAssetsLibrary.ID)
		{
			empty = parentWeb.ServerRelativeUrl;
		}
		else
		{
			empty = folder.DocumentLibrary.DefaultViewUrl;
			if (folder.ParentFolder != folder.DocumentLibrary.RootFolder)
			{
				empty = SPUtilityInternal.AppendQueryStringParameterToUrl(empty, "RootFolder", folder.ParentFolder.ServerRelativeUrl);
			}
		}
		return empty;
	}

	internal static void GetWopiRedirectXml(out string xml)
	{
		xml = string.Empty;
		AttemptedGetWopiRedirectXml = true;
		if (SPFileUrlRedirectManager.Local == null || !SPFileUrlRedirectManager.HasWopiBinding())
		{
			return;
		}
		WopiZone wOPIZone = SPFileUrlRedirectManager.Local.WOPIZone;
		Dictionary<string, bool> dictionary = new Dictionary<string, bool>();
		foreach (ActionEntry discoveryActionEntry in DiscoveryActionEntries)
		{
			if (discoveryActionEntry.Zone == wOPIZone && (discoveryActionEntry.Action == WopiAction.View || discoveryActionEntry.ClaimsDefault || discoveryActionEntry.Action == WopiAction.EditNew))
			{
				bool flag = !string.IsNullOrEmpty(discoveryActionEntry.Extension);
				string text = (flag ? discoveryActionEntry.Extension : discoveryActionEntry.ProgId);
				if (!IsSuppressed(text, discoveryActionEntry.Action))
				{
					dictionary[text.ToUpperInvariant()] = flag;
				}
			}
		}
		if (dictionary.Count == 0)
		{
			return;
		}
		using SPChunkedStringBuffer sPChunkedStringBuffer = new SPChunkedStringBuffer();
		using SPXmlTextWriter sPXmlTextWriter = new SPXmlTextWriter(sPChunkedStringBuffer);
		sPXmlTextWriter.WriteStartDocument();
		sPXmlTextWriter.WriteStartElement("ServerFiles");
		foreach (string key in dictionary.Keys)
		{
			bool flag2 = dictionary[key];
			string text2 = (flag2 ? key : string.Empty);
			string text3 = (flag2 ? string.Empty : key);
			string wOPIRedirectUrl = GetWOPIRedirectUrl(text2, text3, SPTypeOfRedirect.None);
			string wOPIRedirectUrl2 = GetWOPIRedirectUrl(text2, text3, SPTypeOfRedirect.GetCreateRedirect);
			if (!string.IsNullOrEmpty(wOPIRedirectUrl) || !string.IsNullOrEmpty(wOPIRedirectUrl2))
			{
				sPXmlTextWriter.WriteStartElement("Mapping");
				if (!string.IsNullOrEmpty(text2))
				{
					sPXmlTextWriter.WriteAttributeString("FileExtension", text2);
				}
				if (!string.IsNullOrEmpty(text3))
				{
					sPXmlTextWriter.WriteAttributeString("ProgId", text3);
				}
				if (!string.IsNullOrEmpty(wOPIRedirectUrl))
				{
					sPXmlTextWriter.WriteAttributeString("RedirectUrlTemplate", wOPIRedirectUrl);
				}
				if (!string.IsNullOrEmpty(wOPIRedirectUrl2))
				{
					sPXmlTextWriter.WriteAttributeString("CreateRedirectUrlTemplate", wOPIRedirectUrl2);
				}
				sPXmlTextWriter.WriteAttributeString("NoGetRedirect", "TRUE");
				sPXmlTextWriter.WriteEndElement();
			}
		}
		sPXmlTextWriter.WriteEndElement();
		sPXmlTextWriter.WriteEndDocument();
		sPXmlTextWriter.Flush();
		xml = sPChunkedStringBuffer.ToString();
	}

	internal static bool HasViewListItems(SPBasePermissions perms)
	{
		return (perms & SPBasePermissions.ViewListItems) == SPBasePermissions.ViewListItems;
	}

	internal static bool HasOpenItems(SPBasePermissions perms)
	{
		return (perms & SPBasePermissions.OpenItems) == SPBasePermissions.OpenItems;
	}

	internal static bool PermsValidForRead(SPBasePermissions perms)
	{
		if (!HasViewListItems(perms))
		{
			return HasOpenItems(perms);
		}
		return true;
	}

	internal static bool PermsValidForWrite(SPBasePermissions perms)
	{
		return (perms & SPBasePermissions.EditListItems) == SPBasePermissions.EditListItems;
	}

	internal static SPInformationRightsManagementSettings GetIrmSettings(SPList list)
	{
		if (list == null)
		{
			ULS.SendTraceTag(2412819u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "Can't get IRM Settings for null list");
			return null;
		}
		try
		{
			return list.InformationRightsManagementSettings;
		}
		catch (NotSupportedException ex)
		{
			ULS.SendTraceTag(2412820u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "IRM Settings are not supported on this list [ID: {0}].  \n{1}", list.ID, ex);
			return null;
		}
	}

	internal static SPEffectiveInformationRightsManagementSettings GetIrmSettings(SPFile file)
	{
		if (file == null)
		{
			ULS.SendTraceTag(8943809u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "Can't get IRM Settings for null file");
			return null;
		}
		return file.EffectiveInformationRightsManagementSettings;
	}

	internal static bool IsWacDisabledDueToIrm(SPList list)
	{
		return GetIrmSettings(list)?.DisableDocumentBrowserView ?? false;
	}

	internal static bool IsWacDisabledDueToIrm(SPFile file)
	{
		return GetIrmSettings(file)?.DisableDocumentBrowserView ?? false;
	}

	internal static string GetWopiUrlForAction(SPWOPIAction wopiAction)
	{
		string text = null;
		Uri contextUri = SPAlternateUrl.ContextUri;
		if (contextUri != null)
		{
			text = contextUri.OriginalString;
			if (!string.IsNullOrEmpty(text))
			{
				bool flag = false;
				text = text.Split('?')[0];
				if (!string.IsNullOrEmpty(text))
				{
					NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(contextUri.Query);
					if (nameValueCollection != null)
					{
						string text2 = "?";
						foreach (string item in nameValueCollection)
						{
							if (!string.IsNullOrEmpty(item))
							{
								string valueToEncode = nameValueCollection[item];
								if (string.Compare(item, "action", StringComparison.OrdinalIgnoreCase) == 0)
								{
									flag = true;
									valueToEncode = wopiAction.ToString();
								}
								text = text + text2 + SPHttpUtility.UrlKeyValueEncode(item, valueToEncode);
								text2 = "&";
							}
						}
					}
				}
				if (!flag)
				{
					text = null;
				}
			}
		}
		return text;
	}

	internal static string GetWOPIRestrictedTargetUrl(object spFileOrFolder, SPWOPIFrameAction frameAction)
	{
		SPFile sPFile = spFileOrFolder as SPFile;
		SPFolder sPFolder = spFileOrFolder as SPFolder;
		if (sPFile == null && sPFolder == null)
		{
			ULS.SendTraceTag(2990611u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "GetWOPIRestrictedTargetUrl: Invalid spFileOrFolder: {0}", spFileOrFolder);
			return string.Empty;
		}
		SPWOPIAction requestedAction;
		string restriction;
		switch (frameAction)
		{
		case SPWOPIFrameAction.Syndicate:
			requestedAction = SPWOPIAction.Syndicate;
			restriction = "SYNDICATE";
			break;
		case SPWOPIFrameAction.LegacyWebService:
			requestedAction = SPWOPIAction.LegacyWebService;
			restriction = "LEGACYWEBSERVICE";
			break;
		default:
			ULS.SendTraceTag(2990612u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "GetWOPIRestrictedTargetUrl: Invalid SPWOPIAction: {0}", frameAction);
			return string.Empty;
		}
		SPWeb sPWeb = ((sPFile != null) ? sPFile.Web : sPFolder.ParentWeb);
		SPRegionalSettings spSettings = null;
		try
		{
			spSettings = ((sPWeb.CurrentUser == null || sPWeb.CurrentUser.RegionalSettings == null) ? sPWeb.RegionalSettings : sPWeb.CurrentUser.RegionalSettings);
		}
		catch (Exception ex)
		{
			if (SPUtility.FIsFatalException(ex))
			{
				throw;
			}
			ULS.SendTraceTag(2990613u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "GetWOPIRestrictedTargetUrl: Unexpected exception trying to get SPRegionalSettings: {0}", ex);
		}
		if (!GetWOPITargetInternal(HttpContext.Current, sPWeb, ref spFileOrFolder, ref requestedAction, spSettings, restriction, out var wopiAppUrl, out var _, out var wopiAccessToken, out var wopiAccessTokenTtl, out var errorMessageToDisplay, out var _))
		{
			ULS.SendTraceTag(2990615u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "GetWOPIRestrictedTargetUrl: Failed to get WOPI target. Error message: '{0}", errorMessageToDisplay);
			return string.Empty;
		}
		if (!string.IsNullOrEmpty(wopiAccessToken))
		{
			wopiAppUrl = string.Format(CultureInfo.InvariantCulture, "{0}&{1}={2}&{3}={4}", wopiAppUrl, "access_token", SPHttpUtility.UrlKeyValueEncode(wopiAccessToken), "access_token_ttl", wopiAccessTokenTtl);
		}
		ULS.SendTraceTag(2990617u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Verbose, "GetWOPIRestrictedTargetUrl: Generated WOPI app url: '{0}", wopiAppUrl);
		return wopiAppUrl;
	}

	internal static bool IsWopiFileUrl(string url)
	{
		if (url == null)
		{
			throw new ArgumentNullException("url");
		}
		string value = "/_vti_bin/wopi.ashx/files/";
		return url.Contains(value);
	}

	internal static bool IsWopiFrameOrDurableLinkUrl(string url)
	{
		if (string.IsNullOrEmpty(url))
		{
			return false;
		}
		int num = url.IndexOf("?", StringComparison.InvariantCulture);
		string text = url;
		string text2 = string.Empty;
		string value = "d=w";
		if (num >= 0)
		{
			text = url.Substring(0, num);
			text2 = url.Substring(num);
		}
		if (!text.EndsWith("WopiFrame.aspx", StringComparison.OrdinalIgnoreCase) && !text.EndsWith("WopiFrame2.aspx", StringComparison.OrdinalIgnoreCase))
		{
			return text2.IndexOf(value, StringComparison.OrdinalIgnoreCase) != -1;
		}
		return true;
	}

	internal static string GetWopiQueryStringValue(string url, string key)
	{
		if (string.IsNullOrEmpty(url))
		{
			return null;
		}
		int num = url.IndexOf("?", StringComparison.InvariantCulture);
		if (num == -1)
		{
			return null;
		}
		int num2 = url.IndexOf(key + "=", num, StringComparison.InvariantCulture);
		if (num2 == -1)
		{
			return null;
		}
		string text = url.Substring(num2 + key.Length + 1);
		int num3 = text.IndexOf("&");
		if (num3 != -1)
		{
			text = text.Substring(0, num3);
		}
		return text;
	}

	internal static string GetWopiSourceDocumentFromQuery(string docUrl)
	{
		string wopiQueryStringValue = GetWopiQueryStringValue(docUrl, "sourcedoc");
		if (string.IsNullOrEmpty(wopiQueryStringValue))
		{
			wopiQueryStringValue = GetWopiQueryStringValue(docUrl, "d");
		}
		return wopiQueryStringValue;
	}
}
