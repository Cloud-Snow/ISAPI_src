using System;
using System.CodeDom.Compiler;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Data.SqlTypes;
using System.Diagnostics;
using System.DirectoryServices;
using System.Globalization;
using System.IO;
using System.IdentityModel.Claims;
using System.Linq;
using System.Net;
using System.Net.Mail;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Security.Permissions;
using System.Security.Principal;
using System.ServiceModel;
using System.ServiceModel.Security;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web;
using System.Web.Caching;
using System.Web.Configuration;
using System.Web.Security;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using System.Xml.Linq;
using System.Xml.Schema;
using System.Xml.XPath;
using Cobalt;
using Cobalt.AllMetrics;
using Cobalt.ComponentMonitoring;
using Microsoft.IdentityModel.Claims;
using Microsoft.IdentityModel.Configuration;
using Microsoft.IdentityModel.Tokens;
using Microsoft.Office.Audit.Schema.SLAPI.SharePoint;
using Microsoft.Office.Audit.Schema.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.AppManagement;
using Microsoft.SharePoint.ApplicationPages.ClientPickerQuery;
using Microsoft.SharePoint.ApplicationRuntime;
using Microsoft.SharePoint.ApplicationServices;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.CoordinatedStreamBuffer;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Email;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Marketplace;
using Microsoft.SharePoint.Marketplace.OfficeProxy;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.SoapServer;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.UserCode;
using Microsoft.SharePoint.Utilities.Sql;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;
using Microsoft.SharePoint.Win32;
using Microsoft.Win32;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Provides tools for converting date and time formats, for obtaining information from user names, for modifying access to sites, and for various other tasks in managing a deployment of Windows SharePoint Services 3.0.</summary>
[ClientCallableType(Name = "Utility", ServerTypeId = "{16f43e7e-bf35-475d-b677-9dc61e549339}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public static class SPUtility
{
	internal class ScriptxSectionInfo
	{
		public bool AllTokens { get; set; }

		public IEnumerable<string> Tokens { get; set; }
	}

	internal class ResxScriptxInfo
	{
		public bool FilePresent { get; set; }

		public bool JustCached { get; set; }

		public bool CamelCaseIdentifiers { get; set; }

		public string JavascriptClassName { get; set; }

		public DateTime LastModified { get; set; }

		public IDictionary<string, ScriptxSectionInfo> SectionInfo { get; set; }

		public ResxScriptxInfo()
		{
			CamelCaseIdentifiers = true;
		}

		public bool IncludeAllTokens(IEnumerable<string> sectionFilter)
		{
			if (FilePresent)
			{
				return sectionFilter?.Any((string section) => SectionInfo[section].AllTokens) ?? SectionInfo.Any((KeyValuePair<string, ScriptxSectionInfo> kvpair) => kvpair.Value.AllTokens);
			}
			return true;
		}
	}

	internal class ResxInfo
	{
		public bool FilePresent { get; set; }

		public string JavascriptClassName { get; set; }

		public DateTime LastModified { get; set; }

		public IDictionary<string, string> TokenValues { get; set; }
	}

	private delegate void AddressReader(MailAddress a);

	private delegate MailAddress FromAddressGenerator(SPWeb web);

	private class CobaltEndpointImpl : CobaltEndpoint
	{
		private readonly SPFile _spFile;

		public CobaltEndpointImpl(SPFile spFile)
		{
			_spFile = spFile;
		}

		public override void ExecuteRequestBatch(RequestBatch requestBatch)
		{
			ExecuteCobaltRequestBatch(requestBatch, new DisposalEscrow(), _spFile);
		}
	}

	internal delegate void ProvisionWikiPage(SPFile wikipage);

	internal enum SPItemIdType
	{
		ItemId,
		RecurrenceInstanceId,
		MasterSeriesId
	}

	[Flags]
	internal enum AppWebUrlParsing
	{
		None = 0,
		AppSiteDomainPrefix = 1,
		SubscriptionName = 2,
		AppSiteDomainId = 4,
		AppWebDomainId = 8,
		All = -1
	}

	private class ContentDBEqualityComparer : IEqualityComparer<SPContentDatabase>
	{
		public bool Equals(SPContentDatabase x, SPContentDatabase y)
		{
			return x.Id == y.Id;
		}

		public int GetHashCode(SPContentDatabase obj)
		{
			return obj.Id.GetHashCode();
		}
	}

	private class SPPrincipalEntityType
	{
		private SPPrincipalType m_Scopes;

		private string[] m_EntityTypes;

		public SPPrincipalType Scopes => m_Scopes;

		public string[] EntityTypes => m_EntityTypes;

		public SPPrincipalEntityType(SPPrincipalType scopes, string[] entityTypes)
		{
			m_Scopes = scopes;
			m_EntityTypes = entityTypes;
		}

		public SPPrincipalEntityType(SPPrincipalType scopes, SPPrincipalSource sources, SPWeb web, SPWebApplication webApplication, SPUrlZone? urlZone)
		{
			m_Scopes = scopes;
			Uri uri = null;
			if (web == null && null == webApplication)
			{
				ULS.SendTraceTag(6165333u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "No web or webapp so this can't be a claims operation. Not calculating EntityTypes.");
				m_EntityTypes = null;
			}
			else if ((sources & SPPrincipalSource.MembershipProvider) == 0 && (sources & SPPrincipalSource.RoleProvider) == 0)
			{
				ULS.SendTraceTag(6165334u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Sources don't include claim provider sources data. Not calculating EntityTypes.");
				m_EntityTypes = null;
			}
			else if (null == (uri = GetClaimsOperationUri(web, webApplication, urlZone)))
			{
				ULS.SendTraceTag(6165335u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Could not load url for web so couldn't calculate EntityTypes. Web: '{0}', WebApp: '{1}'.", (web != null) ? web.ID.ToString() : "null", (webApplication != null) ? webApplication.Id.ToString() : "null");
			}
			else
			{
				m_EntityTypes = SPClaimEntityTypes.ConvertFromPrincipalType(uri, scopes);
				ULS.SendTraceTag(6165336u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "EntityTypes calculated. Web: '{0}', WebApp: '{1}', EntityTypeCount: '{2}'.", (web != null) ? web.ID.ToString() : "null", (webApplication != null) ? webApplication.Id.ToString() : "null", m_EntityTypes.Length);
			}
		}
	}

	private enum SyncClientAuditLogs
	{
		Block_Sync_Client,
		Allow_Sync_Client
	}

	public const string ImagesVersion = "rev=40";

	public const string ImagesVersionStr = "40";

	internal const int Slop = 90;

	/// <summary>Indicates the maximum number of characters that can be used in the name of a file or folder.</summary>
	public const int MaxLeafNameLength = 128;

	public const int MaxUserAccountNameLength = 249;

	public const int MaxUserLogonLength = 251;

	public const string AccessDeniedPage = "AccessDenied.aspx";

	public const string AuthenticatePage = "Authenticate.aspx";

	public const string ErrorPage = "error.aspx";

	public const string SignoutPage = "SignOut.aspx";

	public const string ErrorText = "ErrorText";

	public const string ErrorID = "ErrorID";

	public const string ErrorLinkTextID = "ErrorLinkTextID";

	public const string ErrorLinkNavigateUrl = "ErrorLinkNavigateUrl";

	public const string ErrorHelpLinkText = "ErrorHelpLinkText";

	public const string ErrorHelpKey = "ErrorHelpKey";

	public const string ErrorCorrelationId = "ErrorCorrelationId";

	public const string ErrorTitle = "Title";

	public const string ErrorIsDetailsShown = "IsDetailsShown";

	public const string ConfirmationPageText = "ConfirmationText";

	public const string ConfirmationPageId = "ConfirmationID";

	public const string SuccessPage = "success.aspx";

	public const string IEditableSiteMapProviderEditMode = "IEditableSiteMapProvider_IsRendering";

	public const string IEditableSiteMapProviderRequireDataRefresh = "IEditableSiteMapProvider_RequiresDataRefresh";

	public const string IEditableSiteMapProviderStartingNodeUrl = "IEditableSiteMapProvider_StartingNodeUrl";

	public const string SLAPIErrorCallStack = "SLAPIErrorCallStack";

	internal const string SuccessText = "SuccessText";

	internal const string SuccessTextParam = "SuccessPrm";

	internal const string LinkText = "LinkText";

	internal const string LinkUrl = "LinkUrl";

	internal const string NextUrl = "NextUrl";

	internal const string Icon = "icon";

	internal const string IgnoreRedirectValidation = "IgnoreRedirectValidation";

	private const string ResourceThrottledPage = "Throttle.htm";

	internal const string KEY_Source = "Source";

	private const string KEY_NextUsing = "NextUsing";

	private const string KEY_NextPage = "NextPage";

	internal const string KEY_WebRelativeSource = "WebRelativeSource";

	internal const string VALUE_WebRelativeSource = "1";

	internal const string KEY_RedirectUriFlags = "RedirectUriFlags";

	internal const int VALUE_RedirectUriFlags_WebRelative = 1;

	internal const int VALUE_RedirectUriFlags_Base64UrlEncoded = 2;

	internal const string DesignFlag = "designRender";

	internal const string AuthenticatedWopiRequestFlag = "IsAuthenticatedWopiRequest";

	internal const string DEFAULT_MASTERPAGE_GALLERY_URL = "_catalogs/masterpage";

	public const string DEFAULT_ROOTWEB_MASTERPAGE_GALLERY_URL = "~sitecollection/_catalogs/masterpage";

	internal const string DEFAULT_MASTERPAGE_CSS_FILE_FIELD = "DefaultCssFile";

	internal const string DEFAULT_APP_CSS_FILE = "corev15app.css";

	internal const string DEFAULT_CSS_REGISTRATION_ALIAS = "default";

	internal const string DEFAULT_WEB_LOGO_FILENAME = "siteicon.png";

	internal const string SQUARE_WEB_LOGO_FILENAME_SMALL = "SharePointLogoSquare32.png";

	internal const string SQUARE_WEB_LOGO_FILENAME_MEDIUM = "SharePointLogoSquare48.png";

	internal const string SQUARE_WEB_LOGO_FILENAME_LARGE = "SharePointLogoSquare96.png";

	internal const string ATTACHMENT_URLTOKEN = "Attachments";

	internal const string FORMS_URLTOKEN = "Forms";

	internal const string LISTS_URLTOKEN = "Lists";

	internal const string TEMPLATES_PATH = "Template";

	internal const string FEATURES_PATH = "Template\\Features";

	internal const string RESOURCES_PATH = "Resources";

	internal const string CONFIG_RESOURCES_PATH = "CONFIG\\Resources";

	internal const string CONFIG_ADMIN_RESOURCES_PATH = "CONFIG\\AdminResources";

	internal const string XSD_WSS_PATH = "template\\xml\\wss.xsd";

	internal const string UserCodeXsdTemplateRelativePath = "template\\xml\\usercode.xsd";

	internal const string AppSolutionXsdTemplateRelativePath = "template\\xml\\appsolution.xsd";

	internal const string AppHostWebSolutionXsdTemplateRelativePath = "template\\xml\\apphostwebfeatures.xsd";

	internal const string userAgent_RosebudUA = "Microsoft Data Access Internet Publishing Provider";

	internal const string userAgent_DAVRedir = "Microsoft-WebDAV-MiniRedir";

	internal const string userAgent_Mozilla = "Mozilla";

	internal const string userAgent_FrontPage = "Mozilla/4.0 (compatible; MS FrontPage ";

	internal const string userAgent_Office12 = "MSOffice 12";

	internal const string userAgent_NonBrowser = "non-browser";

	internal const string userAgent_MSSearch = "MS Search";

	internal const string userAgent_Mango = "Microsoft Office Mobile /14.0";

	internal const string userAgent_Robot = "Robot";

	internal const string FBA_Header_FormBasedAuthAccepted = "X-FORMS_BASED_AUTH_ACCEPTED";

	internal const string FBA_Header_Required = "X-Forms_Based_Auth_Required";

	internal const string FBA_Header_ReturnUrl = "X-Forms_Based_Auth_Return_Url";

	internal const string FBA_Header_Error = "X-MSDAVEXT_Error";

	internal const string Header_Content_Length = "Content-Length";

	internal const string WwwAuthenticateHeader = "WWW-Authenticate";

	internal const string HttpHeaderNameClientId = "X-SP-ClientId";

	internal const string HttpHeaderNameContext = "X-SP-Context";

	internal const string QueryStringParamNameAccessToken = "access_token";

	internal const string UsageRequestIdContextKey = "Microsoft.SharePoint.Client.RequestId";

	internal const string V_FORMS_AUTH_NOT_BROWSER = "917656";

	internal const int NO_DESIRED_VERSION_SPECIFIED = 0;

	private const long MinTimePropertyValueTicks = 599266080000000000L;

	internal const long DocLibPropertyMaxLength = 255L;

	internal const long MaxValidationFormulaLength = 1024L;

	internal const long MaxValidationMessageLength = 1024L;

	internal const string SkyDriveProSyncClientRequest = "Microsoft Office SkyDrive Pro";

	internal const string SkyDriveProSyncClientDomainHeader = "X-MachineDomainInfo";

	internal const string SkyDriveProSyncClientMachineID = "X-MachineId";

	private const string GuidRegex = "^([a-fA-F\\d]{8}-([a-fA-F\\d]{4}-){3}[a-fA-F\\d]{12}|\\([a-fA-F\\d]{8}-([a-fA-F\\d]{4}-){3}[a-fA-F\\d]{12}\\)|\\{[a-fA-F\\d]{8}-([a-fA-F\\d]{4}-){3}[a-fA-F\\d]{12}\\}|[a-fA-F\\d]{32})$";

	private const string GuidRegexSp = "^\\{0[x|X][a-fA-F\\d]{8},(0[x|X][a-fA-F\\d]{4},){2}\\{(0[x|X][a-fA-F\\d]{2},){7}0[x|X][a-fA-F\\d]{2}\\}\\}$";

	public const string AppPrincipalQueryParameter = "AppPrincipal";

	public const string AppTitleQueryParameter = "AppTitle";

	public const string AppSourceRedirectPageName = "AppSourceRedirect.aspx";

	public const string PostSourceUriQueryParameter = "PostSourceUri";

	public const string SourceQueryParameter = "Source";

	private const string FOLLOW_LINK_ENABLED = "FollowLinkEnabled";

	private const int messageHeaderHardLimit = 998;

	private const string KEY_DisallowResponseEnd = "Microsoft.SharePoint.DisallowResponseEnd";

	private const string ShareablePropertyName = "Shareable";

	public const string RequestHdrNoLinkOnErrPage = "strNoLinksOnErrPage";

	public const string strTRUE = "TRUE";

	private const string strUplevelBrowserKey = "UplevelBrowser";

	private const string strInternetExplorer = "IE";

	private const string strNetscape = "Netscape";

	private const string EmptyImnPawnHtml = "<span class='ms-spimn-presenceLink'>{0}<img class='{1}' src='{2}' {3} alt='' />{4}</span>";

	internal const string NoAdditionalHeaderAtEndRequestKey = "no-additional-http-header-at-end-request";

	private const long MaxFileSize = 2147483648L;

	private const string MaxFileSizeLimitForODCDownload = "MaxFileSizeLimitForODCDownload";

	internal const string LayoutsUrlPrefix = "~layouts/";

	internal const string WebRelativeLayoutsUrlPrefix = "~siteLayouts/";

	internal const string SiteRelativeLayoutsUrlPrefix = "~siteCollectionLayouts/";

	internal const string LCIDToken = "~lcid";

	internal const string HttpUrlPrefix = "http:";

	internal const string HttpsUrlPrefix = "https:";

	internal const string HttpUrlScheme = "http";

	internal const string HttpsUrlScheme = "https";

	private const string ScriptResourceAxd = "/ScriptResource.axd";

	public const string CustomXslAttribute = "__designer:CustomXsl";

	private const int ShortGuidLength = 22;

	private const string CURRENT_THEME_FOLDER = "15";

	private const int MaxAppWebDomainIdsChars = 14;

	internal const string RteRenderingFlag = "SPRteRendering";

	internal const int CompatibilityLevel14 = 14;

	public const int CompatibilityLevel15 = 15;

	internal const string LAYOUTS_PATH = "Template\\layouts";

	internal const string IMAGES_PATH = "Template\\images";

	private const string RELATIVE_LAYOUTS_URL = "_layouts/";

	private const string LAYOUTS_URL = "/_layouts/";

	private const string RELATIVE_LAYOUTS_LATESTVERSION_INTERNAL = "_layouts/15/";

	internal const string LAYOUTS_LATESTVERSION_INTERNAL = "/_layouts/15/";

	internal const string AjaxLoadQueryString = "AjaxDelta";

	internal const string IsStartPlt1QueryString = "isStartPlt1";

	internal const string SharePointAjaxDelta = "SharePointAjaxDelta";

	internal const string SharePointAjaxDeltaEq = "SharePointAjaxDelta=";

	private static SPVolatileCache<string, string> s_layoutsFileHashCache = new SPVolatileCache<string, string>("Layouts File Hash Cache");

	private static SPVolatileCache<string, SPBasePermissions> s_permLookupCache = new SPVolatileCache<string, SPBasePermissions>("Permissions Lookup Cache");

	private static XmlSchemaSet s_xschsetSharePoint;

	private static bool csiSandboxCreationFails = false;

	private static Regex s_UIVersionRegexOp = null;

	private static Random s_randomGenerator;

	private static string[] s_aspNetSuffixes = new string[4] { ".aspx", ".svc", ".ashx", ".asmx" };

	private static Hashtable mimeTypesIndex;

	private static readonly Guid BlogFeatureId = new Guid("FAF00902-6BAB-4583-BD02-84DB191801D8");

	private static bool? useCookieWorkaround = null;

	private static PropertyInfo ShareablePropertyInfo = null;

	private static NameValueCollection _htmlProgMap;

	private static NameValueCollection _handleUrlMap;

	private static readonly string ImnPawnHtml = "{0}<a href='#' onclick='IMNImageOnClick(event);return false;' class='{1}' {2}>{3}<img name='imnmark' class='{4}' title='' ShowOfflinePawn='1' src='{5}' {6} alt='";

	private static int s_ImnId;

	private static readonly Type[] ObjectType = new Type[4]
	{
		null,
		typeof(string),
		typeof(int),
		typeof(DateTime)
	};

	private static SPVolatileCache<string, MemberInfo> m_memberInfoCacheTable = new SPVolatileCache<string, MemberInfo>();

	private static readonly char[] s_mphex2ch = new char[16]
	{
		'0', '1', '2', '3', '4', '5', '6', '7', '8', '9',
		'A', 'B', 'C', 'D', 'E', 'F'
	};

	private static readonly char[] s_rgSlash = new char[1] { '/' };

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.StaticReadonlyField)]
	public static readonly string WebRelativeUrlPrefix = "~site/";

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.StaticReadonlyField)]
	public static readonly string SiteRelativeUrlPrefix = "~sitecollection/";

	internal static string[] ResolveUserAdProperties = new string[13]
	{
		"objectSID", "mail", "mobile", "displayName", "title", "department", "proxyAddresses", "cn", "samAccountName", "groupType",
		"userAccountControl", "distinguishedName", "objectClass"
	};

	internal static string[] ResolveUserAdPropertiesWithUpn = new string[14]
	{
		"objectSID", "mail", "mobile", "displayName", "title", "department", "proxyAddresses", "cn", "samAccountName", "groupType",
		"userAccountControl", "distinguishedName", "objectClass", "userPrincipalName"
	};

	private static XmlSchemaSet _scriptxSchemaSet;

	private static string[] blogPages = new string[5] { "Category.aspx", "Post.aspx", "Default.aspx", "Date.aspx", "MonthlyArchive.aspx" };

	private static string[] GlobalListNames = new string[11]
	{
		"Lists", "Docs", "WebParts", "ComMd", "Webs", "Workflow", "WFTemp", "Solutions", "Self", "UserInfo",
		"AppPrincipals"
	};

	private static readonly HashSet<string> s_globalList = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
	{
		"Lists", "Docs", "WebParts", "ComMd", "Webs", "Workflow", "WFTemp", "Solutions", "Self", "UserInfo",
		"AppPrincipals"
	};

	private static ContentDBEqualityComparer contentDbEqualityComparer = new ContentDBEqualityComparer();

	internal static Guid s_guidPWASiteFeatureGuid = new Guid("{697C64B9-3DFF-4981-9394-0A62632120EC}");

	private static string s_strRegLoc;

	private static string s_genericSetupPathBase;

	private static int s_genericSetupPathVersion;

	private static bool s_genericSetupPathInitialized;

	internal static Random RandomGenerator
	{
		get
		{
			if (s_randomGenerator == null)
			{
				s_randomGenerator = new Random();
			}
			return s_randomGenerator;
		}
	}

	internal static bool DisableIntranetCalls
	{
		get
		{
			bool result = false;
			SPFarm local = SPFarm.Local;
			if (local != null)
			{
				result = local.Properties["DisableIntranetCalls"] as bool? != false;
			}
			return result;
		}
	}

	internal static bool DisableIntranetCallsFromApps
	{
		get
		{
			bool result = false;
			SPFarm local = SPFarm.Local;
			if (local != null)
			{
				result = local.Properties["DisableIntranetCallsFromApps"] as bool? != false;
			}
			return result;
		}
	}

	internal static bool AllowCustomAppRedirects
	{
		get
		{
			bool result = true;
			SPFarm local = SPFarm.Local;
			if (local != null)
			{
				result = local.Properties["CustomAppRedirect"] as bool? == true;
			}
			return result;
		}
	}

	public static bool DeveloperDashboardIsEnabled => DeveloperDashboard.IsEnabled;

	private static Hashtable MimeTypesIndex
	{
		get
		{
			if (mimeTypesIndex == null)
			{
				mimeTypesIndex = new Hashtable();
				mimeTypesIndex.Add(".323", "text/h323");
				mimeTypesIndex.Add(".*", "application/octet-stream");
				mimeTypesIndex.Add(".accda", "application/msaccess");
				mimeTypesIndex.Add(".accdb", "application/msaccess");
				mimeTypesIndex.Add(".accdc", "application/msaccess");
				mimeTypesIndex.Add(".accde", "application/msaccess");
				mimeTypesIndex.Add(".accdr", "application/msaccess");
				mimeTypesIndex.Add(".accdt", "application/msaccess");
				mimeTypesIndex.Add(".accdw", "application/msaccess");
				mimeTypesIndex.Add(".accft", "application/msaccess");
				mimeTypesIndex.Add(".accvt", "application/msaccess");
				mimeTypesIndex.Add(".acx", "application/internet-property-stream");
				mimeTypesIndex.Add(".addin", "text/xml");
				mimeTypesIndex.Add(".ade", "application/msaccess");
				mimeTypesIndex.Add(".adp", "application/msaccess");
				mimeTypesIndex.Add(".ai", "application/postscript");
				mimeTypesIndex.Add(".aif", "audio/x-aiff");
				mimeTypesIndex.Add(".aifc", "audio/x-aiff");
				mimeTypesIndex.Add(".aiff", "audio/x-aiff");
				mimeTypesIndex.Add(".application", "application/x-ms-application");
				mimeTypesIndex.Add(".asa", "application/xml");
				mimeTypesIndex.Add(".asax", "application/xml");
				mimeTypesIndex.Add(".ascx", "application/xml");
				mimeTypesIndex.Add(".asf", "video/x-ms-asf");
				mimeTypesIndex.Add(".ashx", "application/xml");
				mimeTypesIndex.Add(".asm", "text/plain");
				mimeTypesIndex.Add(".asmx", "application/xml");
				mimeTypesIndex.Add(".aspx", "application/xml");
				mimeTypesIndex.Add(".asr", "video/x-ms-asf");
				mimeTypesIndex.Add(".asx", "video/x-ms-asf");
				mimeTypesIndex.Add(".au", "audio/basic");
				mimeTypesIndex.Add(".avi", "video/x-msvideo");
				mimeTypesIndex.Add(".axs", "application/olescript");
				mimeTypesIndex.Add(".bas", "text/plain");
				mimeTypesIndex.Add(".bcpio", "application/x-bcpio");
				mimeTypesIndex.Add(".bin", "application/octet-stream");
				mimeTypesIndex.Add(".bmp", "image/bmp");
				mimeTypesIndex.Add(".c", "text/plain");
				mimeTypesIndex.Add(".cat", "application/vnd.ms-pkiseccat");
				mimeTypesIndex.Add(".cc", "text/plain");
				mimeTypesIndex.Add(".cd", "text/plain");
				mimeTypesIndex.Add(".cdf", "application/x-cdf");
				mimeTypesIndex.Add(".cer", "application/x-x509-ca-cert");
				mimeTypesIndex.Add(".class", "application/octet-stream");
				mimeTypesIndex.Add(".clp", "application/x-msclip");
				mimeTypesIndex.Add(".cmx", "image/x-cmx");
				mimeTypesIndex.Add(".cod", "image/cis-cod");
				mimeTypesIndex.Add(".config", "application/xml");
				mimeTypesIndex.Add(".contact", "text/x-ms-contact");
				mimeTypesIndex.Add(".coverage", "application/xml");
				mimeTypesIndex.Add(".cpio", "application/x-cpio");
				mimeTypesIndex.Add(".cpp", "text/plain");
				mimeTypesIndex.Add(".crd", "application/x-mscardfile");
				mimeTypesIndex.Add(".crl", "application/pkix-crl");
				mimeTypesIndex.Add(".crt", "application/x-x509-ca-cert");
				mimeTypesIndex.Add(".cs", "text/plain");
				mimeTypesIndex.Add(".csdproj", "text/plain");
				mimeTypesIndex.Add(".csh", "application/x-csh");
				mimeTypesIndex.Add(".csproj", "text/plain");
				mimeTypesIndex.Add(".css", "text/css");
				mimeTypesIndex.Add(".csv", "application/vnd.ms-excel");
				mimeTypesIndex.Add(".cur", "text/plain");
				mimeTypesIndex.Add(".cxx", "text/plain");
				mimeTypesIndex.Add(".datasource", "application/xml");
				mimeTypesIndex.Add(".dcr", "application/x-director");
				mimeTypesIndex.Add(".def", "text/plain");
				mimeTypesIndex.Add(".der", "application/x-x509-ca-cert");
				mimeTypesIndex.Add(".dib", "image/bmp");
				mimeTypesIndex.Add(".dir", "application/x-director");
				mimeTypesIndex.Add(".dll", "application/x-msdownload");
				mimeTypesIndex.Add(".dms", "application/octet-stream");
				mimeTypesIndex.Add(".doc", "application/msword");
				mimeTypesIndex.Add(".docm", "application/vnd.ms-word.document.macroEnabled.12");
				mimeTypesIndex.Add(".docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
				mimeTypesIndex.Add(".dot", "application/msword");
				mimeTypesIndex.Add(".dotm", "application/vnd.ms-word.template.macroEnabled.12");
				mimeTypesIndex.Add(".dotx", "application/vnd.openxmlformats-officedocument.wordprocessingml.template");
				mimeTypesIndex.Add(".dpk", "application/SDPack");
				mimeTypesIndex.Add(".dsp", "text/plain");
				mimeTypesIndex.Add(".dsw", "text/plain");
				mimeTypesIndex.Add(".dtd", "application/xml-dtd");
				mimeTypesIndex.Add(".dtsconfig", "text/xml");
				mimeTypesIndex.Add(".dvi", "application/x-dvi");
				mimeTypesIndex.Add(".dwfx", "model/vnd.dwfx+xps");
				mimeTypesIndex.Add(".dxr", "application/x-director");
				mimeTypesIndex.Add(".edn", "application/vnd.adobe.edn");
				mimeTypesIndex.Add(".eml", "message/rfc822");
				mimeTypesIndex.Add(".eps", "application/postscript");
				mimeTypesIndex.Add(".etd", "application/x-ebx");
				mimeTypesIndex.Add(".etx", "text/x-setext");
				mimeTypesIndex.Add(".evy", "application/envoy");
				mimeTypesIndex.Add(".exe", "application/octet-stream");
				mimeTypesIndex.Add(".fdf", "application/vnd.fdf");
				mimeTypesIndex.Add(".fif", "application/fractals");
				mimeTypesIndex.Add(".flr", "x-world/x-vrml");
				mimeTypesIndex.Add(".gif", "image/gif");
				mimeTypesIndex.Add(".group", "text/x-ms-group");
				mimeTypesIndex.Add(".grv", "application/vnd.groove-injector");
				mimeTypesIndex.Add(".gtar", "application/x-gtar");
				mimeTypesIndex.Add(".gumproj", "text/gumproj");
				mimeTypesIndex.Add(".gz", "application/x-gzip");
				mimeTypesIndex.Add(".h", "text/plain");
				mimeTypesIndex.Add(".hdf", "application/x-hdf");
				mimeTypesIndex.Add(".hlp", "application/winhlp");
				mimeTypesIndex.Add(".hpp", "text/plain");
				mimeTypesIndex.Add(".hqx", "application/mac-binhex40");
				mimeTypesIndex.Add(".hta", "application/hta");
				mimeTypesIndex.Add(".htc", "text/x-component");
				mimeTypesIndex.Add(".htm", "text/html");
				mimeTypesIndex.Add(".html", "text/html");
				mimeTypesIndex.Add(".htt", "text/webviewhtml");
				mimeTypesIndex.Add(".hxa", "application/xml");
				mimeTypesIndex.Add(".hxc", "application/xml");
				mimeTypesIndex.Add(".hxd", "application/octet-stream");
				mimeTypesIndex.Add(".hxe", "application/xml");
				mimeTypesIndex.Add(".hxf", "application/xml");
				mimeTypesIndex.Add(".hxh", "application/octet-stream");
				mimeTypesIndex.Add(".hxi", "application/octet-stream");
				mimeTypesIndex.Add(".hxk", "application/xml");
				mimeTypesIndex.Add(".hxq", "application/octet-stream");
				mimeTypesIndex.Add(".hxr", "application/octet-stream");
				mimeTypesIndex.Add(".hxs", "application/octet-stream");
				mimeTypesIndex.Add(".hxt", "application/xml");
				mimeTypesIndex.Add(".hxv", "application/xml");
				mimeTypesIndex.Add(".hxw", "application/octet-stream");
				mimeTypesIndex.Add(".hxx", "text/plain");
				mimeTypesIndex.Add(".i", "text/plain");
				mimeTypesIndex.Add(".ico", "image/x-icon");
				mimeTypesIndex.Add(".ics", "text/calendar");
				mimeTypesIndex.Add(".idl", "text/plain");
				mimeTypesIndex.Add(".ief", "image/ief");
				mimeTypesIndex.Add(".iii", "application/x-iphone");
				mimeTypesIndex.Add(".inc", "text/plain");
				mimeTypesIndex.Add(".infopathxml", "application/ms-infopath.xml");
				mimeTypesIndex.Add(".inl", "text/plain");
				mimeTypesIndex.Add(".ins", "application/x-internet-signup");
				mimeTypesIndex.Add(".ipproj", "text/plain");
				mimeTypesIndex.Add(".iqy", "text/x-ms-iqy");
				mimeTypesIndex.Add(".isp", "application/x-internet-signup");
				mimeTypesIndex.Add(".jfif", "image/pipeg");
				mimeTypesIndex.Add(".jpe", "image/jpeg");
				mimeTypesIndex.Add(".jpeg", "image/jpeg");
				mimeTypesIndex.Add(".jpg", "image/jpeg");
				mimeTypesIndex.Add(".js", "application/x-javascript");
				mimeTypesIndex.Add(".jtx", "application/x-jtx+xps");
				mimeTypesIndex.Add(".latex", "application/x-latex");
				mimeTypesIndex.Add(".lha", "application/octet-stream");
				mimeTypesIndex.Add(".lsf", "video/x-la-asf");
				mimeTypesIndex.Add(".lst", "text/plain");
				mimeTypesIndex.Add(".lsx", "video/x-la-asf");
				mimeTypesIndex.Add(".lzh", "application/octet-stream");
				mimeTypesIndex.Add(".m13", "application/x-msmediaview");
				mimeTypesIndex.Add(".m14", "application/x-msmediaview");
				mimeTypesIndex.Add(".m1v", "video/mpeg");
				mimeTypesIndex.Add(".m2v", "video/mpeg");
				mimeTypesIndex.Add(".m3u", "audio/x-mpegurl");
				mimeTypesIndex.Add(".mak", "text/plain");
				mimeTypesIndex.Add(".man", "application/x-troff-man");
				mimeTypesIndex.Add(".map", "text/plain");
				mimeTypesIndex.Add(".master", "application/xml");
				mimeTypesIndex.Add(".mda", "application/msaccess");
				mimeTypesIndex.Add(".mdb", "application/x-msaccess");
				mimeTypesIndex.Add(".mde", "application/msaccess");
				mimeTypesIndex.Add(".mdi", "image/vnd.ms-modi");
				mimeTypesIndex.Add(".mdp", "text/plain");
				mimeTypesIndex.Add(".me", "application/x-troff-me");
				mimeTypesIndex.Add(".mfp", "application/x-shockwave-flash");
				mimeTypesIndex.Add(".mht", "message/rfc822");
				mimeTypesIndex.Add(".mhtml", "message/rfc822");
				mimeTypesIndex.Add(".mid", "audio/mid");
				mimeTypesIndex.Add(".midi", "audio/mid");
				mimeTypesIndex.Add(".mk", "text/plain");
				mimeTypesIndex.Add(".mny", "application/x-msmoney");
				mimeTypesIndex.Add(".mod", "video/mpeg");
				mimeTypesIndex.Add(".mov", "video/quicktime");
				mimeTypesIndex.Add(".movie", "video/x-sgi-movie");
				mimeTypesIndex.Add(".mp2", "video/mpeg");
				mimeTypesIndex.Add(".mp2v", "video/mpeg");
				mimeTypesIndex.Add(".mp3", "audio/mpeg");
				mimeTypesIndex.Add(".mpa", "video/mpeg");
				mimeTypesIndex.Add(".mpd", "application/vnd.ms-project");
				mimeTypesIndex.Add(".mpe", "video/mpeg");
				mimeTypesIndex.Add(".mpeg", "video/mpeg");
				mimeTypesIndex.Add(".mpf", "application/vnd.ms-mediapackage");
				mimeTypesIndex.Add(".mpg", "video/mpeg");
				mimeTypesIndex.Add(".mpp", "application/vnd.ms-project");
				mimeTypesIndex.Add(".mpt", "application/vnd.ms-project");
				mimeTypesIndex.Add(".mpv2", "video/mpeg");
				mimeTypesIndex.Add(".mpw", "application/vnd.ms-project");
				mimeTypesIndex.Add(".mpx", "application/vnd.ms-project");
				mimeTypesIndex.Add(".ms", "application/x-troff-ms");
				mimeTypesIndex.Add(".mvb", "application/x-msmediaview");
				mimeTypesIndex.Add(".nws", "message/rfc822");
				mimeTypesIndex.Add(".oda", "application/oda");
				mimeTypesIndex.Add(".odc", "text/x-ms-odc");
				mimeTypesIndex.Add(".odh", "text/plain");
				mimeTypesIndex.Add(".odl", "text/plain");
				mimeTypesIndex.Add(".odp", "application/vnd.oasis.opendocument.presentation");
				mimeTypesIndex.Add(".ods", "application/vnd.oasis.opendocument.spreadsheet");
				mimeTypesIndex.Add(".odt", "application/vnd.oasis.opendocument.text");
				mimeTypesIndex.Add(".ols", "application/vnd.ms-publisher");
				mimeTypesIndex.Add(".one", "application/msonenote");
				mimeTypesIndex.Add(".onepkg", "application/msonenote");
				mimeTypesIndex.Add(".orderedtest", "application/xml");
				mimeTypesIndex.Add(".otl", "text/otl");
				mimeTypesIndex.Add(".p10", "application/pkcs10");
				mimeTypesIndex.Add(".p12", "application/x-pkcs12");
				mimeTypesIndex.Add(".p7b", "application/x-pkcs7-certificates");
				mimeTypesIndex.Add(".p7c", "application/x-pkcs7-mime");
				mimeTypesIndex.Add(".p7m", "application/x-pkcs7-mime");
				mimeTypesIndex.Add(".p7r", "application/x-pkcs7-certreqresp");
				mimeTypesIndex.Add(".p7s", "application/x-pkcs7-signature");
				mimeTypesIndex.Add(".pbm", "image/x-portable-bitmap");
				mimeTypesIndex.Add(".pdf", "application/pdf");
				mimeTypesIndex.Add(".pdx", "application/vnd.adobe.pdx");
				mimeTypesIndex.Add(".pfx", "application/x-pkcs12");
				mimeTypesIndex.Add(".pgm", "image/x-portable-graymap");
				mimeTypesIndex.Add(".pko", "application/ynd.ms-pkipko");
				mimeTypesIndex.Add(".pma", "application/x-perfmon");
				mimeTypesIndex.Add(".pmc", "application/x-perfmon");
				mimeTypesIndex.Add(".pml", "application/x-perfmon");
				mimeTypesIndex.Add(".pmr", "application/x-perfmon");
				mimeTypesIndex.Add(".pmw", "application/x-perfmon");
				mimeTypesIndex.Add(".png", "image/png");
				mimeTypesIndex.Add(".pnm", "image/x-portable-anymap");
				mimeTypesIndex.Add(".pot", "application/vnd.ms-powerpoint");
				mimeTypesIndex.Add(".pot,", "application/vnd.ms-powerpoint");
				mimeTypesIndex.Add(".potm", "application/vnd.ms-powerpoint.template.macroEnabled.12");
				mimeTypesIndex.Add(".potx", "application/vnd.openxmlformats-officedocument.presentationml.template");
				mimeTypesIndex.Add(".ppa", "application/vnd.ms-powerpoint");
				mimeTypesIndex.Add(".ppam", "application/vnd.ms-powerpoint.addin.macroEnabled.12");
				mimeTypesIndex.Add(".ppm", "image/x-portable-pixmap");
				mimeTypesIndex.Add(".pps", "application/vnd.ms-powerpoint");
				mimeTypesIndex.Add(".ppsm", "application/vnd.ms-powerpoint.slideshow.macroEnabled.12");
				mimeTypesIndex.Add(".ppsx", "application/vnd.openxmlformats-officedocument.presentationml.slideshow");
				mimeTypesIndex.Add(".ppt", "application/vnd.ms-powerpoint");
				mimeTypesIndex.Add(".pptm", "application/vnd.ms-powerpoint.presentation.macroEnabled.12");
				mimeTypesIndex.Add(".pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation");
				mimeTypesIndex.Add(".prf", "application/pics-rules");
				mimeTypesIndex.Add(".ps", "application/postscript");
				mimeTypesIndex.Add(".psc1", "application/PowerShell");
				mimeTypesIndex.Add(".pub", "application/x-mspublisher");
				mimeTypesIndex.Add(".pwz", "application/vnd.ms-powerpoint");
				mimeTypesIndex.Add(".qt", "video/quicktime");
				mimeTypesIndex.Add(".ra", "audio/x-pn-realaudio");
				mimeTypesIndex.Add(".ram", "audio/x-pn-realaudio");
				mimeTypesIndex.Add(".ras", "image/x-cmu-raster");
				mimeTypesIndex.Add(".rat", "application/rat-file");
				mimeTypesIndex.Add(".rc", "text/plain");
				mimeTypesIndex.Add(".rc2", "text/plain");
				mimeTypesIndex.Add(".rct", "text/plain");
				mimeTypesIndex.Add(".rdlc", "application/xml");
				mimeTypesIndex.Add(".resx", "application/xml");
				mimeTypesIndex.Add(".rgb", "image/x-rgb");
				mimeTypesIndex.Add(".rgs", "text/plain");
				mimeTypesIndex.Add(".rmf", "application/vnd.adobe.rmf");
				mimeTypesIndex.Add(".rmi", "audio/mid");
				mimeTypesIndex.Add(".roff", "application/x-troff");
				mimeTypesIndex.Add(".rpt", "application/x-rpt");
				mimeTypesIndex.Add(".rqy", "text/x-ms-rqy");
				mimeTypesIndex.Add(".rtf", "application/rtf");
				mimeTypesIndex.Add(".rtx", "text/richtext");
				mimeTypesIndex.Add(".s", "text/plain");
				mimeTypesIndex.Add(".scd", "application/x-msschedule");
				mimeTypesIndex.Add(".sct", "text/scriptlet");
				mimeTypesIndex.Add(".setpay", "application/set-payment-initiation");
				mimeTypesIndex.Add(".setreg", "application/set-registration-initiation");
				mimeTypesIndex.Add(".settings", "application/xml");
				mimeTypesIndex.Add(".sh", "application/x-sh");
				mimeTypesIndex.Add(".shar", "application/x-shar");
				mimeTypesIndex.Add(".sit", "application/x-stuffit");
				mimeTypesIndex.Add(".sitemap", "application/xml");
				mimeTypesIndex.Add(".skin", "application/xml");
				mimeTypesIndex.Add(".sldm", "application/vnd.ms-powerpoint.slide.macroEnabled.12");
				mimeTypesIndex.Add(".sldx", "application/vnd.openxmlformats-officedocument.presentationml.slide");
				mimeTypesIndex.Add(".slk", "application/vnd.ms-excel");
				mimeTypesIndex.Add(".sln", "text/plain");
				mimeTypesIndex.Add(".slupkg-ms", "application/x-ms-license");
				mimeTypesIndex.Add(".snd", "audio/basic");
				mimeTypesIndex.Add(".snippet", "application/xml");
				mimeTypesIndex.Add(".sol", "text/plain");
				mimeTypesIndex.Add(".sor", "text/plain");
				mimeTypesIndex.Add(".spc", "application/x-pkcs7-certificates");
				mimeTypesIndex.Add(".spl", "application/futuresplash");
				mimeTypesIndex.Add(".src", "application/x-wais-source");
				mimeTypesIndex.Add(".srf", "text/plain");
				mimeTypesIndex.Add(".ssisdeploymentmanifest", "text/xml");
				mimeTypesIndex.Add(".sst", "application/vnd.ms-pkicertstore");
				mimeTypesIndex.Add(".stl", "application/vnd.ms-pkistl");
				mimeTypesIndex.Add(".stm", "text/html");
				mimeTypesIndex.Add(".sv4cpio", "application/x-sv4cpio");
				mimeTypesIndex.Add(".sv4crc", "application/x-sv4crc");
				mimeTypesIndex.Add(".svc", "application/xml");
				mimeTypesIndex.Add(".swf", "application/x-shockwave-flash");
				mimeTypesIndex.Add(".t", "application/x-troff");
				mimeTypesIndex.Add(".tar", "application/x-tar");
				mimeTypesIndex.Add(".tcl", "application/x-tcl");
				mimeTypesIndex.Add(".testrunconfig", "application/xml");
				mimeTypesIndex.Add(".tex", "application/x-tex");
				mimeTypesIndex.Add(".texi", "application/x-texinfo");
				mimeTypesIndex.Add(".texinfo", "application/x-texinfo");
				mimeTypesIndex.Add(".tgz", "application/x-compressed");
				mimeTypesIndex.Add(".thmx", "application/vnd.ms-officetheme");
				mimeTypesIndex.Add(".tif", "image/tiff");
				mimeTypesIndex.Add(".tiff", "image/tiff");
				mimeTypesIndex.Add(".tlh", "text/plain");
				mimeTypesIndex.Add(".tli", "text/plain");
				mimeTypesIndex.Add(".tr", "application/x-troff");
				mimeTypesIndex.Add(".trm", "application/x-msterminal");
				mimeTypesIndex.Add(".trx", "application/xml");
				mimeTypesIndex.Add(".tsv", "text/tab-separated-values");
				mimeTypesIndex.Add(".txt", "text/plain");
				mimeTypesIndex.Add(".uls", "text/iuls");
				mimeTypesIndex.Add(".user", "text/plain");
				mimeTypesIndex.Add(".ustar", "application/x-ustar");
				mimeTypesIndex.Add(".vb", "text/plain");
				mimeTypesIndex.Add(".vbdproj", "text/plain");
				mimeTypesIndex.Add(".vbproj", "text/plain");
				mimeTypesIndex.Add(".vcf", "text/x-vcard");
				mimeTypesIndex.Add(".vcg", "application/vnd.groove-vcard");
				mimeTypesIndex.Add(".vcproj", "Application/xml");
				mimeTypesIndex.Add(".vddproj", "text/plain");
				mimeTypesIndex.Add(".vdp", "text/plain");
				mimeTypesIndex.Add(".vdproj", "text/plain");
				mimeTypesIndex.Add(".vdw", "application/vnd.visio");
				mimeTypesIndex.Add(".vdx", "application/vnd.visio");
				mimeTypesIndex.Add(".vsdx", "application/vnd.ms-visio.drawing");
				mimeTypesIndex.Add(".vsdm", "application/vnd.ms-visio.drawing.macroEnabled");
				mimeTypesIndex.Add(".vssx", "application/vnd.ms-visio.stencil");
				mimeTypesIndex.Add(".vssm", "application/vnd.ms-visio.stencil.macroEnabled");
				mimeTypesIndex.Add(".vstx", "application/vnd.ms-visio.template");
				mimeTypesIndex.Add(".vstm", "application/vnd.ms-visio.template.macroEnabled");
				mimeTypesIndex.Add(".vrml", "x-world/x-vrml");
				mimeTypesIndex.Add(".vscontent", "application/xml");
				mimeTypesIndex.Add(".vsd", "application/vnd.visio");
				mimeTypesIndex.Add(".vsi", "application/ms-vsi");
				mimeTypesIndex.Add(".vsl", "application/vnd.visio");
				mimeTypesIndex.Add(".vsmdi", "application/xml");
				mimeTypesIndex.Add(".vsp", "application/vnd.visio");
				mimeTypesIndex.Add(".vspscc", "text/plain");
				mimeTypesIndex.Add(".vss", "application/vnd.visio");
				mimeTypesIndex.Add(".vsscc", "text/plain");
				mimeTypesIndex.Add(".vssettings", "text/xml");
				mimeTypesIndex.Add(".vssscc", "text/plain");
				mimeTypesIndex.Add(".vst", "application/vnd.visio");
				mimeTypesIndex.Add(".vstemplate", "text/xml");
				mimeTypesIndex.Add(".vsto", "application/x-ms-vsto");
				mimeTypesIndex.Add(".vsu", "application/vnd.visio");
				mimeTypesIndex.Add(".vsw", "application/vnd.visio");
				mimeTypesIndex.Add(".vsx", "application/vnd.visio");
				mimeTypesIndex.Add(".vtx", "application/vnd.visio");
				mimeTypesIndex.Add(".wav", "audio/x-wav");
				mimeTypesIndex.Add(".wax", "audio/x-ms-wax");
				mimeTypesIndex.Add(".wbk", "application/msword");
				mimeTypesIndex.Add(".wcm", "application/vnd.ms-works");
				mimeTypesIndex.Add(".wdb", "application/vnd.ms-works");
				mimeTypesIndex.Add(".wdp", "image/vnd.ms-photo");
				mimeTypesIndex.Add(".wiq", "application/xml");
				mimeTypesIndex.Add(".wiz", "application/msword");
				mimeTypesIndex.Add(".wks", "application/vnd.ms-works");
				mimeTypesIndex.Add(".wm", "video/x-ms-wm");
				mimeTypesIndex.Add(".wma", "audio/x-ms-wma");
				mimeTypesIndex.Add(".wmd", "application/x-ms-wmd");
				mimeTypesIndex.Add(".wmf", "application/x-msmetafile");
				mimeTypesIndex.Add(".wmv", "video/x-ms-wmv");
				mimeTypesIndex.Add(".wmx", "video/x-ms-wmx");
				mimeTypesIndex.Add(".wmz", "application/x-ms-wmz");
				mimeTypesIndex.Add(".wpl", "application/vnd.ms-wpl");
				mimeTypesIndex.Add(".wps", "application/vnd.ms-works");
				mimeTypesIndex.Add(".wri", "application/x-mswrite");
				mimeTypesIndex.Add(".wrl", "x-world/x-vrml");
				mimeTypesIndex.Add(".wrz", "x-world/x-vrml");
				mimeTypesIndex.Add(".wsc", "text/scriptlet");
				mimeTypesIndex.Add(".wsdl", "application/xml");
				mimeTypesIndex.Add(".wvx", "video/x-ms-wvx");
				mimeTypesIndex.Add(".xaf", "x-world/x-vrml");
				mimeTypesIndex.Add(".xaml", "application/xaml+xml");
				mimeTypesIndex.Add(".xbap", "application/x-ms-xbap");
				mimeTypesIndex.Add(".xbm", "image/x-xbitmap");
				mimeTypesIndex.Add(".xdp", "application/vnd.adobe.xdp+xml");
				mimeTypesIndex.Add(".xdr", "application/xml");
				mimeTypesIndex.Add(".xfdf", "application/vnd.adobe.xfdf");
				mimeTypesIndex.Add(".xla", "application/vnd.ms-excel");
				mimeTypesIndex.Add(".xlam", "application/vnd.ms-excel.addin.macroEnabled.12");
				mimeTypesIndex.Add(".xlc", "application/vnd.ms-excel");
				mimeTypesIndex.Add(".xld", "application/vnd.ms-excel");
				mimeTypesIndex.Add(".xlk", "application/vnd.ms-excel");
				mimeTypesIndex.Add(".xll", "application/vnd.ms-excel");
				mimeTypesIndex.Add(".xlm", "application/vnd.ms-excel");
				mimeTypesIndex.Add(".xls", "application/vnd.ms-excel");
				mimeTypesIndex.Add(".xlsb", "application/vnd.ms-excel.sheet.binary.macroEnabled.12");
				mimeTypesIndex.Add(".xlsm", "application/vnd.ms-excel.sheet.macroEnabled.12");
				mimeTypesIndex.Add(".xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
				mimeTypesIndex.Add(".xlt", "application/vnd.ms-excel");
				mimeTypesIndex.Add(".xltm", "application/vnd.ms-excel.template.macroEnabled.12");
				mimeTypesIndex.Add(".xltx", "application/vnd.openxmlformats-officedocument.spreadsheetml.template");
				mimeTypesIndex.Add(".xlw", "application/vnd.ms-excel");
				mimeTypesIndex.Add(".xml", "text/xml");
				mimeTypesIndex.Add(".xmta", "application/xml");
				mimeTypesIndex.Add(".xof", "x-world/x-vrml");
				mimeTypesIndex.Add(".xoml", "text/plain");
				mimeTypesIndex.Add(".xpm", "image/x-xpixmap");
				mimeTypesIndex.Add(".xps", "application/vnd.ms-xpsdocument");
				mimeTypesIndex.Add(".xrm-ms", "text/xml");
				mimeTypesIndex.Add(".xsc", "application/xml");
				mimeTypesIndex.Add(".xsd", "application/xml");
				mimeTypesIndex.Add(".xsl", "text/xml");
				mimeTypesIndex.Add(".xslt", "application/xml");
				mimeTypesIndex.Add(".xss", "application/xml");
				mimeTypesIndex.Add(".xwd", "image/x-xwindowdump");
				mimeTypesIndex.Add(".z", "application/x-compress");
				mimeTypesIndex.Add(".zip", "application/zip");
			}
			return mimeTypesIndex;
		}
	}

	private static string ResourceThrottledPageFilePath
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder("Throttle.htm");
			stringBuilder.Insert(0, LAYOUTS_LATESTVERSION);
			return stringBuilder.ToString();
		}
	}

	private static bool UseResourceThrottledPage
	{
		get
		{
			bool result = SPGlobal.IsSPO;
			SPFarm local = SPFarm.Local;
			if (local != null && local.Properties.ContainsKey("ResourceThrottledPageEnabled") && local.Properties["ResourceThrottledPageEnabled"].GetType() == typeof(bool))
			{
				result = (bool)local.Properties["ResourceThrottledPageEnabled"];
			}
			return result;
		}
	}

	private static bool UseCookieWorkaround
	{
		get
		{
			if (!useCookieWorkaround.HasValue)
			{
				Type typeFromHandle = typeof(HttpCookie);
				if (typeFromHandle != null)
				{
					ShareablePropertyInfo = typeFromHandle.GetProperty("Shareable");
				}
				useCookieWorkaround = ShareablePropertyInfo != null;
			}
			return useCookieWorkaround.Value;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static string OriginalServerRelativeRequestUrl => HttpContext.Current?.Request.RawUrl;

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static string OriginalServerRelativeRequestPath => HttpContext.Current?.Request.Path;

	internal static NameValueCollection HtmlProgMap
	{
		get
		{
			if (_htmlProgMap == null)
			{
				using (SPInitializeOnceLock.AcquireWriterLock())
				{
					if (_htmlProgMap == null)
					{
						InitializeHtmlTransinfo();
					}
				}
			}
			return _htmlProgMap;
		}
	}

	internal static NameValueCollection HandleUrlMap
	{
		get
		{
			if (_handleUrlMap == null)
			{
				using (SPInitializeOnceLock.AcquireWriterLock())
				{
					if (_handleUrlMap == null)
					{
						InitializeHtmlTransinfo();
					}
				}
			}
			return _handleUrlMap;
		}
	}

	private static string HtmlTransinfoPath => GetVersionedGenericSetupPath("template\\xml", ContextCompatibilityLevel) + "\\htmltransinfo.xml";

	internal static bool IsUserAnonymous
	{
		get
		{
			HttpContext current = HttpContext.Current;
			if (current != null && current.User != null && current.User.Identity is WindowsIdentity)
			{
				WindowsIdentity windowsIdentity = (WindowsIdentity)current.User.Identity;
				return windowsIdentity.IsAnonymous;
			}
			if (current != null && current.User != null && current.User.Identity is IClaimsIdentity)
			{
				return !current.User.Identity.IsAuthenticated;
			}
			return true;
		}
	}

	internal static bool IsAnonymousAccess
	{
		get
		{
			IPrincipal currentPrincipal = Thread.CurrentPrincipal;
			if (currentPrincipal != null && currentPrincipal.Identity != null && currentPrincipal.Identity.IsAuthenticated)
			{
				return false;
			}
			return true;
		}
	}

	private static XmlSchemaSet ScriptxSchemaSet
	{
		get
		{
			if (_scriptxSchemaSet == null)
			{
				_scriptxSchemaSet = new XmlSchemaSet();
				_scriptxSchemaSet.Add("http://schemas.microsoft.com/sharepoint/resxscriptx", Path.Combine(GetVersionedGenericSetupPath("Template\\XML", 15), "ResxScriptx.xsd"));
			}
			return _scriptxSchemaSet;
		}
	}

	internal static bool EnableAjaxBundling
	{
		get
		{
			if (null != SPWebService.ContentService)
			{
				return SPWebService.ContentService.EnableAjaxBundling;
			}
			return false;
		}
	}

	internal static uint ResourceTag
	{
		get
		{
			if (!(null != SPWebService.ContentService))
			{
				return 0u;
			}
			return SPWebService.ContentService.ResourceTag;
		}
	}

	internal static bool EnableCdn
	{
		get
		{
			if (null != SPWebService.ContentService)
			{
				return SPWebService.ContentService.EnableCdn;
			}
			return false;
		}
	}

	internal static string CdnPrefix
	{
		get
		{
			if (!(null != SPWebService.ContentService))
			{
				return string.Empty;
			}
			return SPWebService.ContentService.CdnPrefix;
		}
	}

	internal static bool EnableSideBySide
	{
		get
		{
			if (null != SPWebService.ContentService)
			{
				return SPWebService.ContentService.EnableSideBySide;
			}
			return false;
		}
	}

	internal static string SideBySideToken
	{
		get
		{
			try
			{
				if (HttpContext.Current != null && ContextCompatibilityLevel >= 15 && EnableSideBySide)
				{
					string text = HttpContext.Current.Items["SideBySideToken"] as string;
					if (text != null)
					{
						return text;
					}
					if ("POST" == HttpContext.Current.Request.HttpMethod)
					{
						string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "SideBySideToken", SPRequestParameterSource.Form);
						if (!string.IsNullOrEmpty(value) && SPWebService.IsSideBySideTokenPattern(value))
						{
							text = value;
						}
						if (string.IsNullOrEmpty(value) && EnableSideBySide)
						{
							HttpContext current = HttpContext.Current;
							if (current != null && current.Handler is Page page)
							{
								ScriptManager current2 = ScriptManager.GetCurrent(page);
								if (current2 != null && !current2.IsInAsyncPostBack)
								{
									text = GetSideBySideTokenFromContext();
								}
							}
						}
					}
					else
					{
						text = GetSideBySideTokenFromContext();
					}
					HttpContext.Current.Items["SideBySideToken"] = text;
					return text;
				}
				return string.Empty;
			}
			catch (Exception ex)
			{
				if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.LogExceptionLoadingSideBySideToken))
				{
					throw;
				}
				string text2 = StackTraceString(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected);
				ULS.SendTraceTag(6825185u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Can't load SideBySideToken. Exception: '{0}', Stack: '{1}'.", ex, text2);
				throw;
			}
		}
	}

	internal static string AppCacheToken
	{
		get
		{
			try
			{
				string text = SPThreadContext.Get("AppCacheToken") as string;
				if (string.IsNullOrEmpty(text) && null != SPWebService.ContentService)
				{
					text = SPWebService.ContentService.AppCacheToken;
					SPThreadContext.Set("AppCacheToken", text);
				}
				return text;
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(7963032u, ULSCat.msoulscat_WSS_General, ex, "Exception when loading AppCacheToken");
				throw;
			}
		}
	}

	internal static bool UseWYukon
	{
		get
		{
			int localMachineRegistryValue = SPUtilityInternal.GetLocalMachineRegistryValue(SPUtilityInternal.VKEY_FPSEVer + "\\WSS", "UseWYukon", 0);
			return localMachineRegistryValue == 1;
		}
	}

	public static string CurrentThemeFolderName => "15";

	internal static string LocalizedContextImagesRoot => "/" + GetLayoutsFolder(ContextCompatibilityLevel) + "/" + Thread.CurrentThread.CurrentUICulture.LCID.ToString(CultureInfo.InvariantCulture) + "/images/";

	public static string DefaultSiteIconFileName => "siteicon.png";

	public static string SquareSiteIconFileNameSmall => "SharePointLogoSquare32.png";

	public static string SquareSiteIconFileNameMedium => "SharePointLogoSquare48.png";

	public static string SquareSiteIconFileNameLarge => "SharePointLogoSquare96.png";

	public static string RELATIVE_LAYOUTS_LATESTVERSION => "_layouts/15/";

	public static string LAYOUTS_LATESTVERSION => "/_layouts/15/";

	public static int ContextCompatibilityLevel
	{
		get
		{
			if (HttpContext.Current != null)
			{
				if (HttpContext.Current.Items["HttpHandlerSPSite"] is SPSite sPSite)
				{
					return sPSite.CompatibilityLevel;
				}
				return SPRequestModule.ContextCompatibilityLevel;
			}
			return 15;
		}
	}

	public static bool IsCompatibilityLevel15Up => ContextCompatibilityLevel >= 15;

	internal static bool IsPWASiteFeatureOn
	{
		get
		{
			SPFeature sPFeature = SPContext.Current.Web.Site.Features[s_guidPWASiteFeatureGuid];
			return sPFeature != null;
		}
	}

	public static string ContextLayoutsFolder => GetLayoutsFolder(ContextCompatibilityLevel);

	public static string ContextImagesRoot => "/" + GetLayoutsFolder(ContextCompatibilityLevel) + "/images/";

	public static string ContextControlTemplatesFolder => GetControlTemplatesFolder(ContextCompatibilityLevel);

	internal static void ResolveThemeOverrideAndShareGenerated(out string themeOverride, out string strShareGenerated)
	{
		themeOverride = null;
		strShareGenerated = null;
		if (HttpContext.Current == null || HttpContext.Current.Request == null)
		{
			return;
		}
		string text = HttpContext.Current.Request["ThemeOverride"];
		if (string.IsNullOrEmpty(text) && HttpContext.Current.Items.Contains("ThemeOverride"))
		{
			text = HttpContext.Current.Items["ThemeOverride"] as string;
		}
		if (string.IsNullOrEmpty(text) || text.Equals("none", StringComparison.OrdinalIgnoreCase))
		{
			themeOverride = text;
		}
		else if (SPContext.Current != null && SPContext.Current.Web != null)
		{
			string themedStylesFolderRootUrl = ThmxTheme.GetThemedStylesFolderRootUrl(shareGenerated: false, SPContext.Current.Web);
			string themedStylesFolderRootUrl2 = ThmxTheme.GetThemedStylesFolderRootUrl(shareGenerated: true, SPContext.Current.Web);
			if (SPUtilityInternal.IndexOfIllegalCharInUrlPath(text) == -1 && (text.StartsWith(themedStylesFolderRootUrl, StringComparison.OrdinalIgnoreCase) || text.StartsWith(themedStylesFolderRootUrl2, StringComparison.OrdinalIgnoreCase)))
			{
				themeOverride = text;
			}
		}
		strShareGenerated = HttpContext.Current.Request["ShareGenerated"];
		if (string.IsNullOrEmpty(strShareGenerated) && HttpContext.Current.Items.Contains("ShareGenerated"))
		{
			strShareGenerated = HttpContext.Current.Items["ShareGenerated"] as string;
		}
	}

	public static string GetImageUrlWithRevision(string imageName)
	{
		return GetImageUrlWithRevisionInternal(imageName, ignoreExistingRev: false);
	}

	private static string GetImageUrlWithRevisionInternal(string imageName, bool ignoreExistingRev)
	{
		if (string.IsNullOrEmpty(imageName))
		{
			return null;
		}
		NameValueCollection paramsFromUrlString = GetParamsFromUrlString(imageName);
		if (string.IsNullOrEmpty(paramsFromUrlString["rev"]) || ignoreExistingRev)
		{
			paramsFromUrlString["rev"] = "40";
			return ConstructUrlWithParams(imageName, paramsFromUrlString);
		}
		return imageName;
	}

	internal static string GetImageUrlWithLatestRevIfAppropriate(string imageName)
	{
		if (string.IsNullOrEmpty(imageName))
		{
			return null;
		}
		string text = imageName;
		if (text.StartsWith("/_layouts", StringComparison.OrdinalIgnoreCase))
		{
			text = GetImageUrlWithRevisionInternal(text, ignoreExistingRev: true);
		}
		return text;
	}

	private static NameValueCollection GetParamsFromUrlString(string imageName)
	{
		if (string.IsNullOrEmpty(imageName))
		{
			return null;
		}
		NameValueCollection result = new NameValueCollection();
		int num = imageName.IndexOf('?');
		string text = "";
		if (num > -1 && num + 1 < imageName.Length)
		{
			text = imageName.Substring(num + 1);
			result = HttpUtility.ParseQueryString(text);
		}
		return result;
	}

	public static string RemoveRevisionFromImageUrl(string imageName)
	{
		if (string.IsNullOrEmpty(imageName))
		{
			return null;
		}
		if (imageName.Contains("?"))
		{
			int num = imageName.IndexOf('?');
			if (num > 0)
			{
				NameValueCollection paramsFromUrlString = GetParamsFromUrlString(imageName);
				if (!string.IsNullOrEmpty(paramsFromUrlString["rev"]))
				{
					paramsFromUrlString.Remove("rev");
					return ConstructUrlWithParams(imageName, paramsFromUrlString);
				}
			}
		}
		return imageName;
	}

	private static string ConstructUrlWithParams(string imageUrl, NameValueCollection queryParams)
	{
		if (string.IsNullOrEmpty(imageUrl))
		{
			return null;
		}
		string text = imageUrl;
		int num = imageUrl.IndexOf('?');
		if (num > -1)
		{
			text = imageUrl.Substring(0, num);
		}
		bool flag = true;
		foreach (string key in queryParams.Keys)
		{
			string text3 = "&";
			if (flag)
			{
				text3 = "?";
				flag = false;
			}
			string text4 = text;
			text = text4 + text3 + SPHttpUtility.UrlKeyValueEncode(key) + "=" + SPHttpUtility.UrlKeyValueEncode(queryParams[key]);
		}
		return text;
	}

	internal static string BuildQueryString(NameValueCollection queryStringItems)
	{
		if (queryStringItems == null)
		{
			return null;
		}
		if (queryStringItems.Count == 0)
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder();
		foreach (string key in queryStringItems.Keys)
		{
			stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(key, queryStringItems[key]));
			stringBuilder.Append("&");
		}
		stringBuilder.Remove(stringBuilder.Length - 1, 1);
		return stringBuilder.ToString();
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static object ExecuteProxyOperation(string assemblyName, string typeName, SPProxyOperationArgs args)
	{
		throw new InvalidOperationException();
	}

	internal static void Swap<T>(ref T a, ref T b)
	{
		T val = a;
		a = b;
		b = val;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static object ExecuteRegisteredProxyOperation(string assemblyName, string typeName, SPProxyOperationArgs args)
	{
		throw new InvalidOperationException();
	}

	internal static int GetLargeObjChunkSize()
	{
		return 64320;
	}

	internal static bool StreamCanStat(Stream data, out long length, out long position)
	{
		length = 0L;
		position = 0L;
		try
		{
			position = data.Position;
			length = data.Length;
		}
		catch (Exception)
		{
			return false;
		}
		return true;
	}

	public static bool IsEmailFollowLinkEnabled(SPWeb web)
	{
		bool result = false;
		if (web != null && web.AllProperties.ContainsKey("FollowLinkEnabled"))
		{
			result = ParseBoolean(web.AllProperties["FollowLinkEnabled"]);
		}
		return result;
	}

	internal static bool IsSimplifiedSiteSharingEnabled()
	{
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SimpleSiteSharing))
		{
			return !IsPWASiteFeatureOn;
		}
		return false;
	}

	public static void SetEmailFollowLinkEnabled(SPWeb web, bool enabled)
	{
		if (IsEmailFollowLinkEnabled(web) != enabled)
		{
			web.AllProperties["FollowLinkEnabled"] = enabled;
			web.Update();
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void SetEventReceiverToSynchronous(SPSite site, string eventReceiverAssembly, string eventReceiverClass, SPEventReceiverType eventReceiverType)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_SetEventReceiverToSynchronous(site.ID, eventReceiverAssembly, eventReceiverClass, (int)eventReceiverType);
		site.SqlSession.ExecuteNonQuery(sPSqlCommand);
	}

	/// <summary>Converts the specified SQL string (in yyyymmdd hh:mm:ss format) to DateTime format.</summary>
	/// <returns>A System.DateTime object that provides the date and time. </returns>
	/// <param name="sqlTime">A string that contains date and time in SQL format.</param>
	public static DateTime CreateDateTimeFromSqlString(string sqlTime)
	{
		if (string.IsNullOrEmpty(sqlTime))
		{
			throw new ArgumentNullException("sqlTime");
		}
		return new DateTime(Convert.ToInt32(sqlTime.Substring(0, 4)), Convert.ToInt32(sqlTime.Substring(4, 2)), Convert.ToInt32(sqlTime.Substring(6, 2)), Convert.ToInt32(sqlTime.Substring(9, 2)), Convert.ToInt32(sqlTime.Substring(12, 2)), Convert.ToInt32(sqlTime.Substring(15, 2)), new GregorianCalendar());
	}

	internal static void RedirectToIsolatedDomainForAppWeb()
	{
		HttpContext current = HttpContext.Current;
		if (current != null)
		{
			SPWeb contextWeb = SPControl.GetContextWeb(current);
			RedirectToIsolatedDomainForAppWeb(current, contextWeb);
		}
	}

	internal static void RedirectToIsolatedDomainForAppWeb(HttpContext context, SPWeb web)
	{
		if (web == null)
		{
			return;
		}
		bool flag = false;
		try
		{
			flag = web.IsAppWeb;
		}
		catch (FileNotFoundException ex)
		{
			ULS.SendTraceTag(5796314u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Unable to determine whether the web is an app web or not due to unexpected error: {0}", ex.ToString());
		}
		if (!flag || Microsoft.SharePoint.Client.Utility.IsClientQuery(context))
		{
			return;
		}
		string text = null;
		string appWebDomainId = null;
		string serverRelativeUrl = SPHttpUtility.UrlPathDecode(SPAlternateUrl.ContextUri.PathAndQuery, allowHashParameter: false);
		if (IsAppWebUrl3(SPAlternateUrl.ContextUri, ref appWebDomainId))
		{
			if (!StsCompareStrings(web.AppWebDomainId, appWebDomainId))
			{
				text = web.Site.BuildFullAppWebUrl(web.AppWebDomainId, serverRelativeUrl);
			}
		}
		else
		{
			text = web.Site.BuildFullAppWebUrl(web.AppWebDomainId, serverRelativeUrl);
		}
		if (text != null)
		{
			Redirect(text, SPRedirectFlags.Trusted, context);
		}
	}

	internal static string CreateSqlStringFromDateTime(DateTime dt)
	{
		return dt.ToString("yyyyMMdd HH:mm:ss", CultureInfo.InvariantCulture);
	}

	internal static bool UIVersionsAreCompatible(int webVersion, string componentVersionStr)
	{
		if (componentVersionStr == null)
		{
			return true;
		}
		componentVersionStr = componentVersionStr.Trim();
		if (string.IsNullOrEmpty(componentVersionStr))
		{
			return true;
		}
		if (webVersion == -1)
		{
			return true;
		}
		if (int.TryParse(componentVersionStr, NumberStyles.Integer, CultureInfo.InvariantCulture, out var result))
		{
			if (3 == result)
			{
				return UIVersionsAreCompatible("<", 4, webVersion);
			}
			if (4 == result)
			{
				return UIVersionsAreCompatible(">", 3, webVersion);
			}
			throw new SPException(SPResource.GetString("InvalidUIVersionString"));
		}
		if (s_UIVersionRegexOp == null)
		{
			s_UIVersionRegexOp = new Regex("(?<operator>=|<|>|<=|>=)\\s*(?<opversion>\\d+)", RegexOptions.ExplicitCapture | RegexOptions.CultureInvariant);
		}
		Match match = s_UIVersionRegexOp.Match(componentVersionStr);
		if (match.Success)
		{
			return UIVersionsAreCompatible(match.Result("${operator}"), Convert.ToInt32(match.Result("${opversion}"), CultureInfo.InvariantCulture), webVersion);
		}
		string[] array = componentVersionStr.Split(new char[1] { ';' }, StringSplitOptions.RemoveEmptyEntries);
		string[] array2 = array;
		foreach (string s in array2)
		{
			if (!int.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out var result2))
			{
				throw new SPException(SPResource.GetString("InvalidUIVersionString"));
			}
			if (result2 == webVersion)
			{
				return true;
			}
		}
		return false;
	}

	internal static bool UIVersionsAreCompatible(string op, int version, int webVersion)
	{
		return op switch
		{
			"=" => webVersion == version, 
			"<" => webVersion < version, 
			">" => webVersion > version, 
			"<=" => webVersion <= version, 
			">=" => webVersion >= version, 
			_ => false, 
		};
	}

	internal static string PermissionName(SPBasePermissions perms)
	{
		StringBuilder stringBuilder = new StringBuilder();
		int num = 0;
		foreach (SPBasePermissions value in Enum.GetValues(typeof(SPBasePermissions)))
		{
			if (value != SPBasePermissions.EmptyMask && value != SPBasePermissions.FullMask && (value & perms) == value)
			{
				stringBuilder.Append(value.ToString());
				stringBuilder.Append(", ");
				num++;
			}
		}
		if (stringBuilder.Length != 0)
		{
			stringBuilder.Remove(stringBuilder.Length - 2, 2);
		}
		return stringBuilder.ToString();
	}

	private static SPBasePermissions ParsePermission(string strPerm)
	{
		if (s_permLookupCache.ContainsKey(strPerm))
		{
			return s_permLookupCache[strPerm];
		}
		SPBasePermissions sPBasePermissions = (SPBasePermissions)Enum.Parse(typeof(SPBasePermissions), strPerm);
		s_permLookupCache[strPerm] = sPBasePermissions;
		return sPBasePermissions;
	}

	internal static SPBasePermissions ParsePermissions(string strPerms)
	{
		SPBasePermissions sPBasePermissions = SPBasePermissions.EmptyMask;
		char[] separator = new char[1] { ',' };
		string[] array = strPerms.Split(separator);
		string[] array2 = array;
		foreach (string strPerm in array2)
		{
			sPBasePermissions |= ParsePermission(strPerm);
		}
		return sPBasePermissions;
	}

	/// <summary>Converts the date and time value from ISO8601 DateTime format (YYYY-MM-DDTHH:MM:SSZ) to system DateTime format (mm/dd/yyyy hh:mm:ss AM or PM).</summary>
	/// <returns>A System.DateTime object that represents the date and time in system DateTime format. </returns>
	/// <param name="strDT">A string that contains the date and time in XMLDATA DateTime format (YYYY-MM-DDTHH:MM:SSZ).</param>
	public static DateTime CreateSystemDateTimeFromXmlDataDateTimeFormat(string strDT)
	{
		return CreateSystemDateTimeFromXmlDataDateTimeFormat(strDT, fPreserveMilliseconds: false);
	}

	internal static SPLanguageCollection CreateLanguageCollectionFromBcp47String(string rfcLangs)
	{
		if (string.IsNullOrEmpty(rfcLangs))
		{
			return null;
		}
		List<SPLanguage> list = new List<SPLanguage>();
		string[] array = rfcLangs.Split(',');
		string[] array2 = array;
		foreach (string text in array2)
		{
			if (!string.IsNullOrEmpty(text))
			{
				int num = text.IndexOf(';');
				string languageTag = text;
				if (num > -1)
				{
					languageTag = text.Substring(0, num).Trim();
				}
				if (SPLanguageSettings.TryParseLanguageTag(languageTag, out var language))
				{
					list.Add(language);
					continue;
				}
				ULS.SendTraceTag(803542u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Culture Not Found '{0}'.", text);
				list.Add(new SPLanguage(-1, text, text));
			}
		}
		return new SPLanguageCollection(list.ToArray());
	}

	internal static string Bcp47StringFromLanguageCollection(SPLanguageCollection languageCollection)
	{
		if (languageCollection == null)
		{
			return null;
		}
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = true;
		if (languageCollection != null)
		{
			foreach (SPLanguage item in languageCollection)
			{
				if (!flag)
				{
					stringBuilder.Append(',');
				}
				else
				{
					flag = false;
				}
				stringBuilder.Append(item.LanguageTag);
			}
		}
		return stringBuilder.ToString();
	}

	internal static SPLanguageCollection GetClientLanguagesOverride(HttpContext httpContext)
	{
		if (httpContext == null)
		{
			return null;
		}
		SPLanguageCollection result = null;
		if (httpContext.Request.Cookies["lcid"] != null)
		{
			int num = int.Parse(httpContext.Request.Cookies["lcid"].Value, NumberFormatInfo.InvariantInfo);
			CultureInfo cultureInfo = new CultureInfo(num, useUserOverride: true);
			result = new SPLanguageCollection(new SPLanguage[1]
			{
				new SPLanguage(num, cultureInfo.Name, cultureInfo.IetfLanguageTag)
			});
		}
		return result;
	}

	internal static SPLanguageCollection GetClientLanguages(HttpContext httpContext)
	{
		if (httpContext == null)
		{
			return null;
		}
		SPLanguageCollection result = null;
		if (httpContext.Request.UserLanguages != null)
		{
			StringBuilder stringBuilder = new StringBuilder();
			string[] userLanguages = httpContext.Request.UserLanguages;
			foreach (string value in userLanguages)
			{
				stringBuilder.Append(value);
				stringBuilder.Append(',');
			}
			result = CreateLanguageCollectionFromBcp47String(stringBuilder.ToString());
		}
		return result;
	}

	internal static DateTime CreateSystemDateTimeFromXmlDataDateTimeFormat(string strDT, bool fPreserveMilliseconds)
	{
		return CreateSystemDateTimeFromXmlDataDateTimeFormat(strDT, fPreserveMilliseconds, fPreserveDateTimeKind: false);
	}

	internal static DateTime CreateSystemDateTimeFromXmlDataDateTimeFormat(string strDT, bool fPreserveMilliseconds, bool fPreserveDateTimeKind)
	{
		if (string.IsNullOrEmpty(strDT))
		{
			throw new ArgumentNullException(strDT);
		}
		int year = Convert.ToInt32(strDT.Substring(0, 4), CultureInfo.InvariantCulture);
		int month = Convert.ToInt32(strDT.Substring(5, 2), CultureInfo.InvariantCulture);
		int day = Convert.ToInt32(strDT.Substring(8, 2), CultureInfo.InvariantCulture);
		int hour = Convert.ToInt32(strDT.Substring(11, 2), CultureInfo.InvariantCulture);
		int minute = Convert.ToInt32(strDT.Substring(14, 2), CultureInfo.InvariantCulture);
		int second = Convert.ToInt32(strDT.Substring(17, 2), CultureInfo.InvariantCulture);
		int millisecond = 0;
		if (fPreserveMilliseconds && strDT.Length >= 23)
		{
			millisecond = Convert.ToInt32(strDT.Substring(20, 3), CultureInfo.InvariantCulture);
		}
		bool flag = false;
		if (fPreserveDateTimeKind)
		{
			flag = strDT.Length > 23 && strDT.Substring(23, 1).ToUpper(CultureInfo.InvariantCulture) == "Z";
		}
		return new DateTime(year, month, day, hour, minute, second, millisecond, new GregorianCalendar(), flag ? DateTimeKind.Utc : DateTimeKind.Unspecified);
	}

	/// <summary>Converts a system DateTime value to ISO8601 DateTime format (yyyy-mm-ddThh:mm:ssZ).</summary>
	/// <returns>A string that contains the date and time in ISO8601 DateTime format. </returns>
	/// <param name="dtValue">A System.DateTime object that represents the system DateTime value in the form mm/dd/yyyy hh:mm:ss AM or PM.</param>
	public static string CreateISO8601DateTimeFromSystemDateTime(DateTime dtValue)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(dtValue.Year.ToString("0000"));
		stringBuilder.Append("-");
		stringBuilder.Append(dtValue.Month.ToString("00"));
		stringBuilder.Append("-");
		stringBuilder.Append(dtValue.Day.ToString("00"));
		stringBuilder.Append("T");
		stringBuilder.Append(dtValue.Hour.ToString("00"));
		stringBuilder.Append(":");
		stringBuilder.Append(dtValue.Minute.ToString("00"));
		stringBuilder.Append(":");
		stringBuilder.Append(dtValue.Second.ToString("00"));
		stringBuilder.Append("Z");
		return stringBuilder.ToString();
	}

	/// <param name="ISO8601Time"></param>
	public static DateTime CreateDateTimeFromISO8601DateTimeString(string ISO8601Time)
	{
		if (string.IsNullOrEmpty(ISO8601Time))
		{
			throw new ArgumentNullException("ISO8601Time");
		}
		return new DateTime(Convert.ToInt32(ISO8601Time.Substring(0, 4)), Convert.ToInt32(ISO8601Time.Substring(5, 2)), Convert.ToInt32(ISO8601Time.Substring(8, 2)), Convert.ToInt32(ISO8601Time.Substring(11, 2)), Convert.ToInt32(ISO8601Time.Substring(14, 2)), Convert.ToInt32(ISO8601Time.Substring(17, 2)), new GregorianCalendar());
	}

	internal static string GenerateMessageId()
	{
		string text = "SharePoint";
		int capacity = 35 + text.Length;
		StringBuilder stringBuilder = new StringBuilder(capacity);
		stringBuilder.Append('<');
		stringBuilder.Append(Guid.NewGuid().ToString("N"));
		stringBuilder.Append('@');
		stringBuilder.Append(text);
		stringBuilder.Append('>');
		return stringBuilder.ToString();
	}

	/// <param name="parentIndex"></param>
	/// <param name="time"></param>
	public static string CreateThreadIndex(string parentIndex, DateTime time)
	{
		if (time.Ticks % 10000000 == 0)
		{
			time = time.AddTicks(RandomGenerator.Next(1, 9999999));
		}
		long num = time.Ticks & 0xFFFFFFFFFFFFFFL;
		StringBuilder stringBuilder;
		if (string.IsNullOrEmpty(parentIndex))
		{
			stringBuilder = new StringBuilder(46);
			stringBuilder.Append("0x");
			CharsOfByte(1, stringBuilder);
			for (int num2 = 6; num2 >= 2; num2--)
			{
				CharsOfByte((byte)(num >> num2 * 8), stringBuilder);
			}
			stringBuilder.Append(Guid.NewGuid().ToString("N"));
			return stringBuilder.ToString();
		}
		int length = parentIndex.Length;
		if (length < 46 || parentIndex.Substring(0, 2).ToLowerInvariant() != "0x" || (length - 46) % 10 != 0)
		{
			throw new ArgumentException();
		}
		string s = parentIndex.Substring(4, 10);
		long num3 = HexStringToLong(s);
		num3 <<= 16;
		for (int i = 46; i < length; i += 10)
		{
			string s2 = parentIndex.Substring(i, 8);
			long num4 = HexStringToLong(s2);
			int num5 = (((num4 & 0x80000000u) == 2147483648u) ? 23 : 18);
			num4 &= -2147483649L;
			num3 += num4 << num5;
		}
		long num6 = Math.Abs(num - num3);
		if (num6 < 562949953421312L)
		{
			num6 &= 0x1FFFFFFFFFFFFL;
			num6 >>= 18;
			num6 &= -2147483649L;
		}
		else
		{
			num6 &= 0x3FFFFFFFFFFFFFL;
			num6 >>= 23;
			num6 |= 0x80000000u;
		}
		stringBuilder = new StringBuilder(length + 10);
		stringBuilder.Append(parentIndex);
		for (int num7 = 3; num7 >= 0; num7--)
		{
			CharsOfByte((byte)(num6 >> num7 * 8), stringBuilder);
		}
		int num8 = Environment.TickCount >> 4;
		CharsOfByte((byte)(num8 & 0xFF), stringBuilder);
		return stringBuilder.ToString();
	}

	/// <param name="s"></param>
	public static long HexStringToLong(string s)
	{
		long num = 0L;
		if (s == null)
		{
			throw new NullReferenceException();
		}
		if (s.Length > 16)
		{
			throw new ArgumentException();
		}
		char[] array = s.ToCharArray();
		for (int i = 0; i < array.Length; i++)
		{
			num <<= 4;
			num += Hex(array[i]);
		}
		return num;
	}

	/// <param name="s"></param>
	public static ulong StringToUInt64(string s)
	{
		if (string.IsNullOrEmpty(s))
		{
			throw new ArgumentNullException();
		}
		if (s.Length > 2 && s.Substring(0, 2) == "0x")
		{
			return Convert.ToUInt64(HexStringToLong(s.Substring(2)));
		}
		return Convert.ToUInt64(s, SPCodeReader.FormatProvider);
	}

	internal static string Base64ToHex(string value)
	{
		if (value == null)
		{
			return null;
		}
		byte[] array = Convert.FromBase64String(value);
		int num = array.Length;
		StringBuilder stringBuilder = new StringBuilder("0x", num + 2);
		byte[] array2 = array;
		foreach (byte b in array2)
		{
			string text = Convert.ToString(b, 16);
			if (text.Length == 1)
			{
				stringBuilder.Append("0");
			}
			stringBuilder.Append(text);
		}
		return stringBuilder.ToString().ToLowerInvariant();
	}

	[SubsetCallableIncludeInternalMember]
	internal static string HexStringFromBytes(byte[] rgb)
	{
		StringBuilder stringBuilder = new StringBuilder("0x", 2 + ((rgb != null) ? (rgb.Length * 2) : 0));
		if (rgb != null)
		{
			foreach (byte b in rgb)
			{
				CharsOfByte(b, stringBuilder);
			}
		}
		return stringBuilder.ToString();
	}

	[SubsetCallableIncludeInternalMember]
	public static byte[] HexStringToByteArray(string hexValue)
	{
		if (hexValue == null)
		{
			throw new ArgumentNullException("hexValue");
		}
		char[] array = hexValue.ToCharArray();
		if (array.Length < 2 || array[0] != '0' || array[1] != 'x')
		{
			throw new ArgumentException(SPResource.GetString(Thread.CurrentThread.CurrentCulture, "InvalidHexRepresentation"));
		}
		int num = 2;
		int num2 = (array.Length - num) / 2;
		byte[] array2 = null;
		if (num2 > 0)
		{
			array2 = new byte[num2];
			for (int i = 0; i < array2.Length; i++)
			{
				array2[i] = (byte)((Hex(array[num]) << 4) | Hex(array[num + 1]));
				num += 2;
			}
		}
		return array2;
	}

	private static string FormatErrorMessage(string originalError)
	{
		return string.Format(CultureInfo.InvariantCulture, "<div class=\"{0}\">{1}</div>", new string[2] { "ms-vb", originalError });
	}

	internal static string ThrottleErrorMessage(SPWeb ParentWeb, SPList list, SPException e)
	{
		SPWebApplication webApplication = ParentWeb.Site.WebApplication;
		bool flag = e != null && e.ErrorCode == -2147024749;
		string text;
		if (flag)
		{
			uint maxQueryLookupFields = webApplication.MaxQueryLookupFields;
			text = FormatErrorMessage(SPResource.GetString("DataViewThrottleQueryJoins", maxQueryLookupFields.ToString(CultureInfo.InvariantCulture)));
		}
		else
		{
			uint maxQueryLookupFields = webApplication.MaxItemsPerThrottledOperation;
			text = FormatErrorMessage(SPResource.GetString("DataViewThrottleText", maxQueryLookupFields.ToString(CultureInfo.InvariantCulture)));
		}
		if (webApplication.UnthrottledPrivilegedOperationWindowEnabled)
		{
			SPTimeZone timeZone = ParentWeb.RegionalSettings.TimeZone;
			DateTime todayStartTime = webApplication.LargeListThrottleSettings.GetTodayStartTime(timeZone);
			DateTime dateTime = todayStartTime.AddHours(webApplication.DailyUnthrottledPrivilegedOperationsDuration);
			text = text + "<br/>" + FormatErrorMessage(SPResource.GetString("DataViewThrottleServiceWindow", todayStartTime.ToLongTimeString(), dateTime.ToLongTimeString()));
		}
		if (!flag && list != null && !list.HasExternalDataSource)
		{
			text = text + "<br/>" + FormatErrorMessage(SPResource.GetString("DataViewThrottleListNoIndex"));
		}
		return text;
	}

	internal static XmlSchemaSet GetSharePointXmlSchemaSet(int desiredPathVersion)
	{
		if (s_xschsetSharePoint == null)
		{
			XmlSchemaSet xmlSchemaSet = new XmlSchemaSet();
			string versionedGenericSetupPath = GetVersionedGenericSetupPath("template\\xml\\wss.xsd", desiredPathVersion);
			xmlSchemaSet.ValidationEventHandler += XsdValidationCallBack;
			xmlSchemaSet.Add(null, versionedGenericSetupPath);
			s_xschsetSharePoint = xmlSchemaSet;
		}
		return s_xschsetSharePoint;
	}

	internal static XmlReaderSettings BuildXmlReaderSettings(int desiredPathVersion, ValidationEventHandler veh)
	{
		XmlSchemaSet sharePointXmlSchemaSet = GetSharePointXmlSchemaSet(desiredPathVersion);
		XmlReaderSettings xmlReaderSettings = new XmlReaderSettings();
		xmlReaderSettings.Schemas = sharePointXmlSchemaSet;
		xmlReaderSettings.ValidationEventHandler += veh;
		xmlReaderSettings.ValidationType = ValidationType.Schema;
		return xmlReaderSettings;
	}

	internal static void XsdValidateXml(XmlTextReader xmlStreamReader, string friendlyName, string pathXsdFile, string tagExpectedRootNode, ValidationEventHandler xsdValEventHandler)
	{
		XsdValidateXml(xmlStreamReader, friendlyName, pathXsdFile, tagExpectedRootNode, 0, xsdValEventHandler);
	}

	internal static void XsdValidateXml(XmlTextReader xmlStreamReader, string friendlyName, string pathXsdFile, string tagExpectedRootNode, int desiredPathVersion, ValidationEventHandler xsdValEventHandler)
	{
		XmlSchemaSet xmlSchemaSet = null;
		XmlReaderSettings xmlReaderSettings = null;
		bool flag = false;
		XmlReader xmlReader = null;
		bool flag2 = false;
		if (xmlStreamReader == null)
		{
			ThrowArgumentExceptionWithTraceTag(1647392375u, ULSCat.msoulscat_WSS_General, "xmlStreamReader", typeof(ArgumentNullException));
		}
		if (!string.IsNullOrEmpty(pathXsdFile))
		{
			xmlSchemaSet = new XmlSchemaSet();
			xmlSchemaSet.ValidationEventHandler += xsdValEventHandler.Invoke;
			xmlSchemaSet.Add(null, pathXsdFile);
		}
		else
		{
			xmlSchemaSet = GetSharePointXmlSchemaSet(desiredPathVersion);
			flag2 = true;
		}
		xmlReaderSettings = new XmlReaderSettings();
		xmlReaderSettings.Schemas = xmlSchemaSet;
		xmlReaderSettings.ValidationEventHandler += xsdValEventHandler;
		xmlReaderSettings.ValidationType = ValidationType.Schema;
		if (string.IsNullOrEmpty(tagExpectedRootNode))
		{
			flag = true;
		}
		try
		{
			xmlReader = XmlReader.Create(xmlStreamReader, xmlReaderSettings);
			while (xmlReader.Read())
			{
				if (!xmlReader.IsStartElement() || flag)
				{
					continue;
				}
				string text = "http://schemas.microsoft.com/sharepoint/:" + tagExpectedRootNode;
				string namespaceURI = xmlReader.NamespaceURI;
				namespaceURI = ((!string.IsNullOrEmpty(namespaceURI)) ? (namespaceURI + ":" + xmlReader.Name) : xmlReader.Name);
				if (namespaceURI != text)
				{
					if (!string.IsNullOrEmpty(friendlyName))
					{
						throw new ArgumentException(SPResource.GetString("RequiredXmlRootTagMismatch", text, friendlyName, namespaceURI));
					}
					ThrowArgumentExceptionWithTraceTag(1647392377u, ULSCat.msoulscat_WSS_General, null, typeof(ArgumentException), "RequiredXmlRootTagMismatchFromXmlData", namespaceURI, text, text);
				}
				flag = true;
			}
		}
		catch (XmlException ex)
		{
			if (!string.IsNullOrEmpty(friendlyName))
			{
				string text2 = SPResource.GetString("XmlExceptionLoadingXMLFile", friendlyName) + ": " + ex.Message;
				ULS.SendTraceTag(926246755u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "{0}", text2);
			}
			else
			{
				TraceMessageFromResourceWithTraceTag(0u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "XmlExceptionLoadingXMLData", ex.Message);
			}
			throw;
		}
		catch (XmlSchemaException ex2)
		{
			if (!string.IsNullOrEmpty(friendlyName))
			{
				string text3 = null;
				text3 = ((!flag2) ? (SPResource.GetString("XmlFailedXsdValidation", friendlyName, pathXsdFile) + ": " + ex2.Message) : (SPResource.GetString("XmlFailedXsdValidation", friendlyName, GetVersionedGenericSetupPath("template\\xml\\wss.xsd", desiredPathVersion)) + ": " + ex2.Message));
				ULS.SendTraceTag(926246756u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "{0}", text3);
			}
			else if (flag2)
			{
				TraceMessageFromResourceWithTraceTag(0u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "XmlDataFailedXsdValidation", GetVersionedGenericSetupPath("template\\xml\\wss.xsd", desiredPathVersion));
			}
			else
			{
				TraceMessageFromResourceWithTraceTag(0u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "XmlDataFailedXsdValidation", pathXsdFile);
			}
			throw;
		}
		finally
		{
			xmlStreamReader.Close();
			xmlReader?.Close();
		}
	}

	private static void XsdValidationCallBack(object sender, ValidationEventArgs evtargs)
	{
		if (evtargs.Exception != null)
		{
			int lineNumber = evtargs.Exception.LineNumber;
			int linePosition = evtargs.Exception.LinePosition;
			ULS.SendTraceTag(1647392378u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Invalid SharePoint XSD: {0} (line {1} char {2})", "template\\xml\\wss.xsd", lineNumber, linePosition);
			throw evtargs.Exception;
		}
		throw new NotImplementedException("Invalid SharePoint XSD: template\\xml\\wss.xsd");
	}

	/// <summary>Validates the form digest control that is used in the current request.</summary>
	/// <returns>If true, the form digest control is valid; otherwise, false. </returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool ValidateFormDigest()
	{
		HttpContext current = HttpContext.Current;
		if (current == null)
		{
			return true;
		}
		return SPControl.GetContextWeb(current)?.ValidateFormDigest() ?? true;
	}

	/// <summary>Returns the outgoing Universal Resource Locator (URL) for the alternate request URL represented by the specified URI.</summary>
	/// <returns>A System.Uri object that represents the outgoing URL and any additional parts of the URL, such as the path, that together compose the complete incoming URL. For example, if the incoming URL is http://incoming and the outgoing URL is http://outgoing, this method returns http://outgoing. If the incoming URL is http://incoming/sites/mySite/Lists/myList/AllItems.aspx, the returned URI object would represent http://outgoing/sites/mySite/Lists/myList/AllItems.aspx. If no outgoing URL is defined for the zone associated with the incoming URL, or that incoming URL is not included in a collection of alternate URLs, Windows SharePoint Services returns the same System.Uri that was passed as parameter to this method. </returns>
	/// <param name="url">A System.Uri object that represents the request URL.</param>
	public static Uri AlternateServerUrlFromHttpRequestUrl(Uri url)
	{
		SPFarm local = SPFarm.Local;
		if (local == null)
		{
			throw new InvalidOperationException(SPResource.GetString("OperationInvalidInRemoteFarm"));
		}
		return local.AlternateUrlCollections.RebaseUriWithAlternateUri(url);
	}

	[Obsolete("Please write your own SPQuery,this call will be throttled for big list.")]
	public static SPQuery AllItemsQuery(string ViewFields)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.ViewFields = ViewFields;
		sPQuery.ViewAttributes = "Scope=\"Recursive\"";
		return sPQuery;
	}

	internal static void StableSort<TKey, TValue>(TKey[] keys, TValue[] items, IComparer<TKey> comparer)
	{
		StableSort(keys, items, 0, keys.Length, comparer);
	}

	internal static void StableSort<TKey, TValue>(TKey[] keys, TValue[] items, int index, int length, IComparer<TKey> comparer)
	{
		if (length > 1)
		{
			StableSort(keys, null, items, null, index, index + length - 1, comparer);
		}
	}

	private static void StableSort<TKey, TValue>(TKey[] keys, TKey[] keysTemp, TValue[] items, TValue[] itemsTemp, int left, int right, IComparer<TKey> comparer)
	{
		if (right - left > 16)
		{
			if (keysTemp == null)
			{
				keysTemp = new TKey[keys.Length];
				itemsTemp = new TValue[items.Length];
			}
			int num = (left + right) / 2;
			StableSort(keys, keysTemp, items, itemsTemp, left, num, comparer);
			StableSort(keys, keysTemp, items, itemsTemp, num + 1, right, comparer);
			StableMerge(keys, keysTemp, items, itemsTemp, left, num, right, comparer);
		}
		else if (right > left)
		{
			InsertionSort(keys, items, left, right, comparer);
		}
	}

	private static void InsertionSort<TKey, TValue>(TKey[] keys, TValue[] items, int left, int right, IComparer<TKey> comparer)
	{
		for (int i = left + 1; i <= right; i++)
		{
			TKey val = keys[i];
			TValue val2 = items[i];
			int num = i - 1;
			while (num >= left && comparer.Compare(keys[num], val) > 0)
			{
				keys[num + 1] = keys[num];
				items[num + 1] = items[num];
				num--;
			}
			keys[num + 1] = val;
			items[num + 1] = val2;
		}
	}

	private static void StableMerge<TKey, TValue>(TKey[] keys, TKey[] keysTemp, TValue[] items, TValue[] itemsTemp, int indexLeft, int indexMid, int indexRight, IComparer<TKey> comparer)
	{
		int num = indexLeft;
		int num2 = indexMid + 1;
		int num3 = 0;
		int num4 = indexRight - indexLeft + 1;
		while (num <= indexMid && num2 <= indexRight)
		{
			if (comparer.Compare(keys[num], keys[num2]) > 0)
			{
				keysTemp[num3] = keys[num2];
				itemsTemp[num3] = items[num2];
				num2++;
			}
			else
			{
				keysTemp[num3] = keys[num];
				itemsTemp[num3] = items[num];
				num++;
			}
			num3++;
		}
		if (num3 < num4)
		{
			if (num <= indexMid)
			{
				Array.Copy(keys, num, keysTemp, num3, num4 - num3);
				Array.Copy(items, num, itemsTemp, num3, num4 - num3);
			}
			else
			{
				Array.Copy(keys, num2, keysTemp, num3, num4 - num3);
				Array.Copy(items, num2, itemsTemp, num3, num4 - num3);
			}
		}
		Array.Copy(keysTemp, 0, keys, indexLeft, num4);
		Array.Copy(itemsTemp, 0, items, indexLeft, num4);
	}

	internal static bool StsCompareStrings(string str1, string str2)
	{
		return SPUtilityInternal.StsCompareStrings(str1, str2);
	}

	internal static int StsBinaryCompareIndexOf(string str1, string str2)
	{
		return SPUtilityInternal.StsBinaryCompareIndexOf(str1, str2);
	}

	internal static bool StsStartsWith(string strMain, string strBegining)
	{
		return SPUtilityInternal.StsStartsWith(strMain, strBegining);
	}

	internal static bool StsEndsWith(string strMain, string strEnd)
	{
		return SPUtilityInternal.StsEndsWith(strMain, strEnd);
	}

	public static string AutoHyperlinking(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return value;
		}
		using SPRequestAny sPRequestAny = SPFarm.RequestAny;
		return AutoHyperLinking(sPRequestAny.Request, value);
	}

	internal static string AutoHyperLinking(SPWeb web, string str)
	{
		return AutoHyperLinking(web.Request, str);
	}

	internal static string AutoHyperLinking(SPRequest req, string str)
	{
		SPStringCallback sPStringCallback = new SPStringCallback();
		req.ApplyAutoHyperLinking(str, sPStringCallback);
		return sPStringCallback.StringResult;
	}

	internal static bool IsAbsoluteUrl(string strUrl)
	{
		if (strUrl == null)
		{
			return false;
		}
		for (int i = 0; i < strUrl.Length; i++)
		{
			char c = strUrl[i];
			if (c == ':')
			{
				return true;
			}
			if (('a' > c || c > 'z') && ('A' > c || c > 'Z') && ('0' > c || c > '9') && c != '-' && c != '+' && c != '.')
			{
				return strUrl.IndexOf("<%", i) != -1;
			}
		}
		return false;
	}

	internal static string StsUrlValidation(string strUrl)
	{
		return SPUtilityInternal.StsUrlValidation(strUrl);
	}

	internal static string GetUrlKeyValue(string url, string keyName)
	{
		int start;
		int ndx;
		return GetUrlKeyValue(url, keyName, out start, out ndx);
	}

	internal static string GetUrlKeyValue(string url, string keyName, out int start, out int ndx2)
	{
		string result = null;
		if (LocateUrlKeyValue(url, keyName, out start, out ndx2))
		{
			result = url.Substring(start, ndx2 - start);
			result = HttpUtility.UrlDecode(result);
		}
		return result;
	}

	internal static bool LocateUrlKeyValue(string url, string keyName, out int start, out int ndx2)
	{
		start = 0;
		ndx2 = 0;
		if (url == null)
		{
			return false;
		}
		int num = url.IndexOf("&" + keyName + "=", StringComparison.OrdinalIgnoreCase);
		if (num < 0)
		{
			num = url.IndexOf("?" + keyName + "=", StringComparison.OrdinalIgnoreCase);
		}
		if (num < 0)
		{
			return false;
		}
		ndx2 = url.IndexOf('&', num + 1);
		if (ndx2 < 0)
		{
			ndx2 = url.Length;
		}
		start = num + keyName.Length + 2;
		return true;
	}

	internal static string RemoveUrlKey(string url, string keyName)
	{
		if (url == null)
		{
			return null;
		}
		int num = url.IndexOf("&" + keyName + "=", StringComparison.OrdinalIgnoreCase);
		if (num < 0)
		{
			num = url.IndexOf("?" + keyName + "=", StringComparison.OrdinalIgnoreCase);
		}
		if (num < 0)
		{
			return url;
		}
		int num2 = url.IndexOf('&', num + 1);
		if (num2 < 0)
		{
			return url.Substring(0, num);
		}
		return url.Remove(num + 1, num2 - num);
	}

	internal static string RemovePagingArgs(string strUrl)
	{
		Regex regex = new Regex("&p_[^&]*", RegexOptions.IgnoreCase | RegexOptions.Compiled);
		strUrl = regex.Replace(strUrl, "");
		strUrl = RemoveUrlKey(strUrl, "Paged");
		strUrl = RemoveUrlKey(strUrl, "PagedPrev");
		strUrl = RemoveUrlKey(strUrl, "PageFirstRow");
		strUrl = RemoveUrlKey(strUrl, "PageLastRow");
		return strUrl;
	}

	internal static string MakeUrlWithKeyValue(string url, string strKey, string strValue)
	{
		if (url == null)
		{
			return null;
		}
		StringBuilder stringBuilder = new StringBuilder(url.Length + strKey.Length + strValue.Length + 2);
		int num = url.IndexOf('?');
		if (num < 0)
		{
			num = url.IndexOf('#');
		}
		if (num < 0)
		{
			stringBuilder.Append(url);
		}
		else
		{
			stringBuilder.Append(url, 0, num);
		}
		stringBuilder.Append('?');
		stringBuilder.Append(strKey);
		stringBuilder.Append('=');
		stringBuilder.Append(strValue);
		return stringBuilder.ToString();
	}

	internal static string ConvertToServiceRelUrl(string strUrl, string strBaseUrl)
	{
		if (strBaseUrl == null || !StsStartsWith(strBaseUrl, "/") || strUrl == null || !StsStartsWith(strUrl, "/"))
		{
			throw new ArgumentException();
		}
		if (strUrl.Length > 1 && strUrl[strUrl.Length - 1] == '/')
		{
			strUrl = strUrl.Substring(0, strUrl.Length - 1);
		}
		if (strBaseUrl.Length > 1 && strBaseUrl[strBaseUrl.Length - 1] == '/')
		{
			strBaseUrl = strBaseUrl.Substring(0, strBaseUrl.Length - 1);
		}
		if (!StsStartsWith(strUrl, strBaseUrl))
		{
			throw new ArgumentException();
		}
		if (strBaseUrl == "/")
		{
			return strUrl.Substring(1);
		}
		if (strUrl.Length == strBaseUrl.Length)
		{
			return "";
		}
		return strUrl.Substring(strBaseUrl.Length + 1);
	}

	internal static List<string> ExtractQueryStringKeys(Uri sourceUri)
	{
		if (null == sourceUri)
		{
			throw new ArgumentNullException("url");
		}
		List<string> list = new List<string>();
		string query = sourceUri.Query;
		if (!string.IsNullOrEmpty(query) && query.Length > 1)
		{
			query = query.Substring(1);
			StringSplitOptions options = StringSplitOptions.RemoveEmptyEntries;
			string[] array = query.Split(new char[1] { '&' }, options);
			string[] array2 = array;
			foreach (string text in array2)
			{
				list.Add(text.Split(new char[1] { '=' }, options)[0]);
			}
		}
		return list;
	}

	internal static bool EndsWithAspNetSuffix(string str)
	{
		for (int i = 0; i < s_aspNetSuffixes.Length; i++)
		{
			if (StsEndsWith(str, s_aspNetSuffixes[i]))
			{
				return true;
			}
		}
		return false;
	}

	internal static string GetMobilePageUrl(HttpContext context, SPWeb web, string path)
	{
		if (context == null)
		{
			throw new ArgumentException("no context");
		}
		string text = ((!string.IsNullOrEmpty(path)) ? path : context.Request.Url.AbsolutePath);
		string result = string.Empty;
		try
		{
			result = GetMobilePageUrl(text, web, context);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(6410655u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Failed to retrieve mobile page URL from input '{0}'. Exception: {1}", text, ex);
			using SPWeb web2 = web.Site.OpenWeb(text, requireExactUrl: false);
			result = GetMobilePageUrl(text, web2, context);
		}
		return result;
	}

	internal static string GetMobilePageUrl(string serverRelativePath, SPWeb web, HttpContext context)
	{
		if (string.IsNullOrEmpty(serverRelativePath))
		{
			throw new ArgumentNullException("serverRelativePath");
		}
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		string text = string.Empty;
		try
		{
			text = web.GetWebRelativeUrlFromUrl(serverRelativePath, includeQueryString: false, canonicalizeUrl: false);
		}
		catch (ArgumentException)
		{
		}
		if (string.IsNullOrEmpty(text))
		{
			return string.Empty;
		}
		string url = string.Empty;
		string touchAppUrl = SPTouchAppHelper.GetTouchAppUrl(web, context.Request);
		if (!string.IsNullOrEmpty(touchAppUrl))
		{
			return touchAppUrl;
		}
		switch (GetItemUrlType(text))
		{
		case ItemUrlType.Attachment:
			url = SPMobileUtility.GetMobileAttachmentUrl(serverRelativePath, web, context);
			break;
		case ItemUrlType.File:
			url = SPMobileUtility.GetMobileFileUrl(serverRelativePath, web, context);
			break;
		case ItemUrlType.Library:
		case ItemUrlType.List:
		{
			string fileExtension = SPMobileUtility.GetFileExtension(serverRelativePath);
			url = (StsCompareStrings(fileExtension, "aspx") ? SPMobileUtility.GetMobileListUrl(serverRelativePath, web) : SPMobileUtility.GetMobileFileUrl(serverRelativePath, web, context));
			break;
		}
		case ItemUrlType.RootFile:
			url = SPMobileUtility.GetMobileRootFileUrl(serverRelativePath, web, context);
			break;
		}
		return SPMobileUtility.AppendRequestQueryStrings(url);
	}

	internal static string GetShortDateStringFromGregorianDate(DateTime datetime)
	{
		SimpleDate di = new SimpleDate(datetime.Year, datetime.Month, datetime.Day);
		int jDay = SPIntlCal.LocalToJulianDay(SPCalendarType.Gregorian, ref di);
		DateOptions dateOptions = SPContext.Current.RegionalSettings.DateOptions;
		SPIntlCal.JulianDayToLocal(dateOptions.CalendarType, jDay, ref di);
		return dateOptions.GetShortDateString(di);
	}

	internal static ItemUrlType GetItemUrlType(string webRelativePath)
	{
		if (string.IsNullOrEmpty(webRelativePath) || webRelativePath.IndexOf('?') != -1)
		{
			throw new ArgumentException();
		}
		ItemUrlType itemUrlType = ItemUrlType.Invalid;
		string[] array = webRelativePath.Split(new char[1] { '/' }, StringSplitOptions.RemoveEmptyEntries);
		bool flag = StsCompareStrings(array[0], "Lists");
		bool flag2 = false;
		bool flag3 = false;
		switch (array.Length)
		{
		case 1:
			if (array[0].LastIndexOf('.') != -1)
			{
				itemUrlType = ItemUrlType.RootFile;
			}
			break;
		case 2:
			if (StsCompareStrings(array[0], "_layouts"))
			{
				itemUrlType = ItemUrlType.Layouts;
			}
			break;
		case 3:
			flag3 = StsCompareStrings(array[1], "Forms");
			if (flag && !flag3)
			{
				itemUrlType = ItemUrlType.List;
			}
			if (!flag && flag3)
			{
				itemUrlType = ItemUrlType.Library;
			}
			break;
		case 4:
			flag3 = StsCompareStrings(array[2], "Forms");
			if (flag && flag3)
			{
				itemUrlType = ItemUrlType.Library;
			}
			break;
		case 5:
			flag2 = StsCompareStrings(array[2], "Attachments");
			if (flag && flag2)
			{
				itemUrlType = ItemUrlType.Attachment;
			}
			break;
		}
		if (itemUrlType == ItemUrlType.Invalid && array.Length >= 2)
		{
			itemUrlType = ItemUrlType.File;
		}
		return itemUrlType;
	}

	internal static string AppendDialogToUrl(string url)
	{
		if (url.Contains("?IsDlg=1") || url.Contains("&IsDlg=1"))
		{
			return url;
		}
		int num = url.IndexOf('#');
		if (num < 0)
		{
			return string.Format(CultureInfo.InvariantCulture, "{0}{1}IsDlg=1", new object[2]
			{
				url,
				(url.IndexOf('?') < 0) ? "?" : "&"
			});
		}
		string text = url.Substring(num);
		url = url.Substring(0, num);
		return string.Format(CultureInfo.InvariantCulture, "{0}{1}IsDlg=1{2}", new object[3]
		{
			url,
			(url.IndexOf('?') < 0) ? "?" : "&",
			text
		});
	}

	internal static bool IsDialogUrl(string url)
	{
		if (!url.Contains("?IsDlg=1"))
		{
			return url.Contains("&IsDlg=1");
		}
		return true;
	}

	internal static Guid[] ConvertByteArrayToGuidArray(object objBytes)
	{
		object[] array = (object[])objBytes;
		int num = 0;
		Guid[] array2 = new Guid[array.Length];
		object[] array3 = array;
		for (int i = 0; i < array3.Length; i++)
		{
			byte[] b = (byte[])array3[i];
			ref Guid reference = ref array2[num++];
			reference = new Guid(b);
		}
		return array2;
	}

	internal static void ValidateHostName(string strHost)
	{
		for (int i = 0; i < strHost.Length; i++)
		{
			if (!char.IsLetterOrDigit(strHost[i]) && strHost[i] != '.' && strHost[i] != '-')
			{
				throw new SPException(SPResource.GetString("ContainsIllegalChar", strHost, strHost[i]));
			}
		}
	}

	internal static string DsnToConnectionString(string strServer, string strDatabase, string strUser, string strPassword)
	{
		return new SPSqlConnectionString(strServer, strDatabase, strUser, strPassword).ToString();
	}

	/// <summary>Validates the connection string for the content database or the configuration database.</summary>
	/// <param name="globalAdmin">A <see cref="T:Microsoft.SharePoint.Administration.SPGlobalAdmin" /> object.</param>
	/// <param name="strDbServer">A string that contains the name of the database server.</param>
	/// <param name="strDbName">A string that contains the name of the database.</param>
	/// <param name="strDbUser">A string that contains the user name for the database account when SQL authentication is used. Pass null as the value for this parameter when Windows authentication is used.</param>
	/// <param name="strDbPassword">A string that contains the database password when SQL authentication is used. Pass null as the value for this parameter when Microsoft Windows authentication is used.</param>
	[Obsolete("This method is not longer needed.", false)]
	public static void ValidateDatabaseConnectionString(SPGlobalAdmin globalAdmin, string strDbServer, string strDbName, string strDbUser, string strDbPassword)
	{
		if (strDbName == null)
		{
			strDbName = "master";
		}
		SPSqlConnectionString sPSqlConnectionString = new SPSqlConnectionString(strDbServer, strDbName, strDbUser, strDbPassword);
		SqlConnection sqlConnection = new SqlConnection(sPSqlConnectionString.ToString());
		sqlConnection.Open();
		sqlConnection.Close();
	}

	internal static long GetObjectSize(object value)
	{
		if (value == null)
		{
			return 0L;
		}
		long num = 0L;
		Type type = value.GetType();
		switch (type.FullName)
		{
		case "System.Boolean":
			num = 1L;
			break;
		case "System.Byte":
			num = 1L;
			break;
		case "System.Char":
			num = 2L;
			break;
		case "System.Int32":
			num = 4L;
			break;
		case "System.Int16":
			num = 2L;
			break;
		case "System.Int64":
			num = 8L;
			break;
		case "System.Double":
			num = 8L;
			break;
		case "System.Single":
			num = 4L;
			break;
		case "System.Decimal":
			num = 16L;
			break;
		case "System.SByte":
			num = 1L;
			break;
		case "System.DateTimeOffset":
			num = 8L;
			break;
		case "System.DateTime":
			num = 8L;
			break;
		case "System.TimeSpan":
			num = 8L;
			break;
		case "System.Guid":
			num = Marshal.SizeOf(value);
			break;
		case "System.String":
			num = ((string)value).Length * 2;
			break;
		case "System.Byte[]":
			num = ((byte[])value).Length;
			break;
		case "System.Char[]":
			num = ((char[])value).Length * 2;
			break;
		default:
			num = -1L;
			ULS.SendTraceTag(1953930u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Unhandled data type passed");
			break;
		}
		return num;
	}

	internal static bool IsUserSiteAdmin(SPSite site)
	{
		SPWeb sPWeb = site.FindAnyOpenWeb();
		return sPWeb?.Request.IsCurrentUserSiteAdmin(sPWeb.Url) ?? site.Request.IsCurrentUserSiteAdmin(site.Url);
	}

	/// <summary>Uses the specified global administration object to determine whether the specified user name is valid.</summary>
	/// <returns>If true, the user name is valid; otherwise, false. </returns>
	/// <param name="globalAdmin">A <see cref="T:Microsoft.SharePoint.Administration.SPGlobalAdmin" /> object that represents global administrative settings for the server or server farm.</param>
	/// <param name="strLoginName">A string that contains the user name.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public static bool IsLoginValid(SPGlobalAdmin globalAdmin, string strLoginName)
	{
		bool bIsUserAccount = false;
		return IsLoginValid(globalAdmin, strLoginName, out bIsUserAccount);
	}

	/// <summary>Uses the specified global administration object to determine whether the specified user name is valid and whether it corresponds to a user account.</summary>
	/// <returns>If true, the user name is valid; otherwise, false. </returns>
	/// <param name="globalAdmin">A <see cref="T:Microsoft.SharePoint.Administration.SPGlobalAdmin" /> object that represents global administrative settings for the server or server farm.</param>
	/// <param name="strLoginName">A string that contains the user name.</param>
	/// <param name="bIsUserAccount">true to specify that the account is a user account; otherwise, false.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public static bool IsLoginValid(SPGlobalAdmin globalAdmin, string strLoginName, out bool bIsUserAccount)
	{
		if (strLoginName == null)
		{
			throw new ArgumentNullException("strLoginName");
		}
		if (string.IsNullOrEmpty(strLoginName))
		{
			throw new ArgumentException(SPResource.GetString("ArgumentIsEmptyString"), "strLoginName");
		}
		bool flag = false;
		bIsUserAccount = false;
		string strDomainName;
		SPAdvApi32.SID_NAME_USE sidUse;
		if (SPClaimEncodingManager.IsEncodedClaim(strLoginName))
		{
			SPClaim sPClaim = SPClaimEncodingManager.DecodeClaim(strLoginName);
			SPOriginalIssuerType issuerType = SPOriginalIssuers.GetIssuerType(sPClaim.OriginalIssuer);
			if (SPOriginalIssuerType.TrustedProvider == issuerType)
			{
				throw new InvalidOperationException();
			}
			bIsUserAccount = SPClaimProviderManager.IsIdentityClaim(sPClaim.ClaimType, sPClaim.OriginalIssuer);
			flag = true;
		}
		else if (SPAdvApi32.LookupAccountName(strLoginName, out strDomainName, out sidUse) != null)
		{
			flag = true;
			bIsUserAccount = sidUse == SPAdvApi32.SID_NAME_USE.SidTypeUser;
		}
		else
		{
			flag = false;
		}
		return flag;
	}

	/// <summary>Uses the specified site collection to determine whether the specified user name is valid.</summary>
	/// <returns>If true, the user name is valid; otherwise, false. </returns>
	/// <param name="site">A <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the site.</param>
	/// <param name="strLoginName">A string that contains the user name.</param>
	public static bool IsLoginValid(SPSite site, string strLoginName)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (null == site.WebApplication)
		{
			throw new ArgumentException(null, "site");
		}
		if (strLoginName == null)
		{
			throw new ArgumentNullException("strLoginName");
		}
		if (string.IsNullOrEmpty(strLoginName))
		{
			throw new ArgumentException(SPResource.GetString("ArgumentIsEmptyString"), "strLoginName");
		}
		bool flag = false;
		if (site.WebApplication.UseClaimsAuthentication)
		{
			if (SPClaimEncodingManager.IsEncodedClaim(strLoginName))
			{
				return true;
			}
			return false;
		}
		if (SPAdvApi32.LookupAccountName(strLoginName, out var _, out var _) != null)
		{
			return true;
		}
		return false;
	}

	private static string GetFullNameFromLogin(AuthenticationMode authMode, string membershipProviderName, SPRequest req, string loginName)
	{
		string text = null;
		if (AuthenticationMode.Windows != authMode)
		{
			string providerName = GetProviderName(loginName);
			string accountName = GetAccountName(loginName);
			if (!string.Equals(membershipProviderName, providerName, StringComparison.CurrentCultureIgnoreCase))
			{
				throw new SPException(SPResource.GetString("CannotFindUser"));
			}
			if (!string.Equals(providerName, "c", StringComparison.OrdinalIgnoreCase) && !string.Equals(providerName, "i", StringComparison.OrdinalIgnoreCase) && !SPClaimEncodingManager.IsEncodedClaimUser(loginName))
			{
				text = accountName;
			}
			else
			{
				try
				{
					IClaimsIdentity claimsIdentity = null;
					Microsoft.IdentityModel.Claims.Claim claim = null;
					if ((HttpContext.Current == null || HttpContext.Current.User == null || (claimsIdentity = HttpContext.Current.User.Identity as IClaimsIdentity) == null || !string.Equals(claimsIdentity.Name, accountName, StringComparison.OrdinalIgnoreCase)) && (Thread.CurrentPrincipal == null || (claimsIdentity = Thread.CurrentPrincipal.Identity as IClaimsIdentity) == null || !string.Equals(claimsIdentity.Name, accountName, StringComparison.OrdinalIgnoreCase)))
					{
						claimsIdentity = null;
					}
					if (claimsIdentity != null && (claim = claimsIdentity.Claims.GetSingleClaim(SPClaimTypes.IdentityProvider)) != null && claim.Value != null && string.IsNullOrEmpty(claim.Value))
					{
						text = claim.Value;
					}
					else if (SPClaimEncodingManager.IsEncodedClaimUser(loginName))
					{
						SPClaim sPClaim = SPClaimEncodingManager.DecodeClaim(loginName);
						SPOriginalIssuerType issuerType = SPOriginalIssuers.GetIssuerType(sPClaim.OriginalIssuer);
						if (SPOriginalIssuerType.TrustedProvider == issuerType || SPOriginalIssuerType.Forms == issuerType)
						{
							text = GetDisplayUserName(sPClaim);
						}
						else if (SPOriginalIssuerType.Windows == issuerType)
						{
							text = req.GetNTFullNamefromLogin(sPClaim.Value);
						}
					}
				}
				catch (Exception)
				{
					text = null;
				}
			}
			if (text == null)
			{
				text = GetDisplayUserName(loginName);
			}
		}
		else
		{
			text = req.GetNTFullNamefromLogin(loginName);
		}
		return text;
	}

	private static string GetDisplayUserName(SPClaim claim)
	{
		if (claim == null)
		{
			throw new ArgumentNullException("claim");
		}
		if (!SPClaimProviderManager.IsIdentityClaim(claim.ClaimType, claim.OriginalIssuer))
		{
			throw new ArgumentException(null, "claim");
		}
		string result = null;
		try
		{
			SPOriginalIssuerType issuerType = SPOriginalIssuers.GetIssuerType(claim.OriginalIssuer);
			if (SPOriginalIssuerType.TrustedProvider == issuerType || SPOriginalIssuerType.Forms == issuerType)
			{
				string issuerIdentifier = SPOriginalIssuers.GetIssuerIdentifier(claim.OriginalIssuer);
				result = string.Format(CultureInfo.InvariantCulture, "{0} [{1}]", new object[2] { claim.Value, issuerIdentifier });
			}
			else if (SPOriginalIssuerType.Windows == issuerType)
			{
				result = claim.Value;
			}
		}
		catch (Exception)
		{
			result = null;
		}
		return result;
	}

	public static string GetDisplayUserName(string userName)
	{
		if (string.IsNullOrEmpty(userName))
		{
			throw new ArgumentNullException("userName");
		}
		string text = userName;
		if (!SPClaimEncodingManager.IsEncodedClaimUser(userName))
		{
			text = userName;
		}
		else
		{
			try
			{
				SPClaim claim = SPClaimEncodingManager.DecodeClaim(userName);
				text = GetDisplayUserName(claim);
				if (text == null)
				{
					text = userName;
				}
			}
			catch (Exception)
			{
				text = userName;
			}
		}
		return text;
	}

	/// <summary>Returns the display name of the site user who has the specified user name.</summary>
	/// <returns>A string that contains the display name of the user. </returns>
	/// <param name="site">A <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the site.</param>
	/// <param name="loginName">A string that contains the user name of the user.</param>
	public static string GetFullNameFromLogin(SPSite site, string loginName)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (site.IisSettings == null)
		{
			throw new ArgumentNullException("site.IisSettings");
		}
		return GetFullNameFromLogin(site.IisSettings.AuthenticationMode, site.IisSettings.MembershipProviderName, site.Request, loginName);
	}

	private static string GetFullNameFromLoginEx(AuthenticationMode authMode, string membershipProviderName, SPRequest req, string loginName, out bool bIsDL)
	{
		if (AuthenticationMode.Windows != authMode)
		{
			bIsDL = false;
			return GetFullNameFromLogin(authMode, membershipProviderName, req, loginName);
		}
		return req.GetNTFullNamefromLoginEx(loginName, out bIsDL);
	}

	/// <summary>Returns the display name of a user on the specified site based on the user name and a Boolean value indicating whether the user object represents a distribution list.</summary>
	/// <returns>A string that contains the user name. </returns>
	/// <param name="site">A <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the site.</param>
	/// <param name="loginName">A string that contains the user name of the user.</param>
	/// <param name="bIsDL">true to specify that the user object represents a distribution list; otherwise, false.</param>
	public static string GetFullNameFromLoginEx(SPSite site, string loginName, out bool bIsDL)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (site.IisSettings == null)
		{
			throw new ArgumentNullException("site.IisSettings");
		}
		return GetFullNameFromLoginEx(site.IisSettings.AuthenticationMode, site.IisSettings.MembershipProviderName, site.Request, loginName, out bIsDL);
	}

	/// <param name="loginName"></param>
	/// <param name="bIsDL"></param>
	public static string GetFullNameFromLoginEx(string loginName, out bool bIsDL)
	{
		using SPRequest req = SPFarm.RequestNoAuth;
		return GetFullNameFromLoginEx(AuthenticationMode.Windows, string.Empty, req, loginName, out bIsDL);
	}

	/// <summary>Returns the display name of the user on a server or server farm with the specified user name.</summary>
	/// <returns>A string that contains the display name of the user. </returns>
	/// <param name="globalAdmin">A <see cref="T:Microsoft.SharePoint.Administration.SPGlobalAdmin" /> object that represents global administrative settings for the server or server farm.</param>
	/// <param name="loginName">A string that contains the user name of the user.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public static string GetFullNameFromLogin(SPGlobalAdmin globalAdmin, string loginName)
	{
		using SPRequest req = SPFarm.Request;
		return GetFullNameFromLogin(AuthenticationMode.Windows, string.Empty, req, loginName);
	}

	/// <summary>Returns the domain user account of the user based on the specified e-mail address.</summary>
	/// <returns>A string that contains the domain user account. </returns>
	/// <param name="site">A <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the site to which the user belongs.</param>
	/// <param name="email">A string that contains the e-mail address of the user.</param>
	[Obsolete("Use SPUtility.ResolvePrincipal instead")]
	public static string GuessLoginNameFromEmail(SPSite site, string email)
	{
		return GetLoginName(site, email, inputIsEmailOnly: false);
	}

	/// <summary>Returns the domain user account of the user based on the specified site collection and e-mail address.</summary>
	/// <returns>A string that contains the domain user account. </returns>
	/// <param name="site">A <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the site to which the user belongs.</param>
	/// <param name="email">A string that contains the e-mail address of the user.</param>
	[Obsolete("Use SPUtility.ResolvePrincipal instead")]
	public static string GetLoginNameFromEmail(SPSite site, string email)
	{
		return GetLoginName(site, email, inputIsEmailOnly: true);
	}

	private static string GetLoginName(SPSite site, string email, bool inputIsEmailOnly)
	{
		string result = null;
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		SPPrincipalInfo sPPrincipalInfo = ResolvePrincipal(site.RootWeb, email, SPPrincipalType.User, SPPrincipalSource.Windows | SPPrincipalSource.MembershipProvider, null, inputIsEmailOnly);
		if (sPPrincipalInfo != null)
		{
			result = sPPrincipalInfo.LoginName;
		}
		return result;
	}

	/// <param name="site"></param>
	/// <param name="strName"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static object GetNonAdminGlobalSettings(SPSite site, string strName)
	{
		object obj = null;
		using SPGlobalAdmin sPGlobalAdmin = new SPGlobalAdmin();
		return sPGlobalAdmin.Config.Properties[strName];
	}

	/// <summary>Returns a Boolean value that indicates whether the current user has access to the specified site or list.</summary>
	/// <returns>If true, the user has access to the site or list; otherwise, false.</returns>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</param>
	/// <param name="objType">A <see cref="T:Microsoft.SharePoint.SPObjectType" /> value that specifies whether the object is a list or a site.</param>
	/// <param name="objID">The ID of the list or site.</param>
	[Obsolete("Use the SPWeb.RequestAccessEnabled and SPList.RequestAccessEnabled instead")]
	public static bool GetRequestAccess(SPWeb web, SPObjectType objType, string objID)
	{
		if (web == null)
		{
			return false;
		}
		switch (objType)
		{
		case SPObjectType.Web:
			return web.RequestAccessEnabled;
		case SPObjectType.List:
			try
			{
				if (web.Lists == null)
				{
					return false;
				}
				SPList sPList = web.Lists[new Guid(objID)];
				return sPList.RequestAccessEnabled;
			}
			catch (Exception)
			{
				return false;
			}
		default:
			return false;
		}
	}

	/// <summary>Sends a request for access in an e-mail message to the owner of the list or site.</summary>
	/// <returns>If true, the e-mail is sent to the owner; otherwise, false. </returns>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</param>
	/// <param name="objType">A <see cref="T:Microsoft.SharePoint.SPObjectType" /> value that specifies whether the object is a list or a site.</param>
	/// <param name="objId">The ID of the list or site.</param>
	/// <param name="txtMessageBody">A string that contains the message to communicate to the owner.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool SendRequestAccessToOwner(SPWeb web, SPObjectType objType, string objId, string txtMessageBody)
	{
		if (objType != SPObjectType.Web && SPObjectType.List != objType)
		{
			return false;
		}
		if (web == null)
		{
			return false;
		}
		string requestAccessEmail = web.GetRequestAccessEmail();
		MailMessage mailMessage = new MailMessage(fAppendHtmlTag: true, fHtmlEncode: false);
		mailMessage.Web = web;
		mailMessage.To = requestAccessEmail;
		mailMessage.From = string.Empty;
		mailMessage.Subject = SPResource.GetVersionedString15((objType == SPObjectType.Web) ? "RequestAccessEmailSubject" : "RequestAccessEmailSubjectList");
		mailMessage.Body = txtMessageBody;
		mailMessage.AppendEmailFooter = true;
		return mailMessage.FSend();
	}

	private static void ResolveAddressesForEmail(SPWeb web, IEnumerable<string> addresses, AddressReader func, List<string> invalidEmailUsers, List<string> nonSiteUsers)
	{
		if (addresses == null)
		{
			return;
		}
		if (invalidEmailUsers == null)
		{
			throw new ArgumentNullException("invalidEmailUsers");
		}
		if (nonSiteUsers == null)
		{
			throw new ArgumentNullException("nonSiteUsers");
		}
		foreach (string address in addresses)
		{
			if (string.IsNullOrEmpty(address))
			{
				continue;
			}
			SPPrincipalInfo sPPrincipalInfo = ResolvePrincipal(web, address, SPPrincipalType.All, SPPrincipalSource.All, inputIsEmailOnly: false, addToUserInfoList: false, matchUserInfoList: true);
			if (sPPrincipalInfo == null)
			{
				ULS.SendTraceTag(4231877u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "ResolveAddressesForEmail : No user is resolved from the input '{0}'.", address);
				nonSiteUsers.Add(address);
				continue;
			}
			if (sPPrincipalInfo.PrincipalId <= 0)
			{
				ULS.SendTraceTag(4231878u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "ResolveAddressesForEmail : Resolved user is not registered as the site collection user.");
				nonSiteUsers.Add(address);
				continue;
			}
			if (!string.IsNullOrEmpty(sPPrincipalInfo.Email))
			{
				try
				{
					func(new MailAddress(sPPrincipalInfo.Email, (sPPrincipalInfo.DisplayName != null) ? sPPrincipalInfo.DisplayName : "", Encoding.UTF8));
				}
				catch (FormatException)
				{
					ULS.SendTraceTag(5017804u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "ResolveAddressesForEmail : Resolved user with id '{0}' has invalid email address.", sPPrincipalInfo.PrincipalId);
					invalidEmailUsers.Add(address);
				}
				continue;
			}
			ULS.SendTraceTag(5017805u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "ResolveAddressesForEmail : Resolved user with id '{0}' has no email address.", sPPrincipalInfo.PrincipalId);
			if (!string.IsNullOrEmpty(sPPrincipalInfo.Email) || !sPPrincipalInfo.IsSharePointGroup || !web.DoesUserHavePermissions(SPBasePermissions.BrowseUserInfo))
			{
				continue;
			}
			SPGroup byNameNoThrow = web.SiteGroups.GetByNameNoThrow(sPPrincipalInfo.LoginName);
			if (byNameNoThrow == null)
			{
				continue;
			}
			foreach (SPUser user in byNameNoThrow.Users)
			{
				if (!string.IsNullOrEmpty(user.Email))
				{
					try
					{
						func(new MailAddress(user.Email, (user.Name != null) ? user.Name : "", Encoding.UTF8));
					}
					catch (FormatException)
					{
						ULS.SendTraceTag(5017806u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "ResolveAddressesForEmail : Expanding SPGroup with id '{0}'. User with id '{1}' has invalid email address.", byNameNoThrow.ID, user.ID);
						invalidEmailUsers.Add(address);
					}
				}
				else
				{
					ULS.SendTraceTag(5017807u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "ResolveAddressesForEmail : Expanding SPGroup with id '{0}'. User with id '{1}' has no email address.", byNameNoThrow.ID, user.ID);
				}
			}
		}
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	internal static string GetLowerCaseString(string sourceValue, int lcid)
	{
		if (string.IsNullOrEmpty(sourceValue))
		{
			return sourceValue;
		}
		return sourceValue.ToLower(CultureInfo.GetCultureInfo(lcid));
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	internal static List<string> GetUserPermissionLevels()
	{
		List<string> list = new List<string>();
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		SPUser currentUser = contextWeb.CurrentUser;
		if (currentUser == null)
		{
			list.Add(SPRoleType.Reader.ToString());
			return list;
		}
		using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.EnumeratePermissions))
		{
			try
			{
				bool flag = SPTenantAdmin.IsCurrentUserTenantAdministrator();
				bool userIsSiteAdminInSystem = contextWeb.Site.UserIsSiteAdminInSystem;
				if (flag || userIsSiteAdminInSystem)
				{
					list.Add(SPRoleType.Administrator.ToString());
					return list;
				}
			}
			catch (UnauthorizedAccessException ex)
			{
				ULS.SendTraceTag(4544641u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPUtility.GetUserPermissionLevels: Cannot get user roles for user{0}, web{1}, error message: {2}", currentUser.ID, contextWeb.Url, ex.Message);
			}
			SPPermissionInfo userEffectivePermissionInfo = contextWeb.GetUserEffectivePermissionInfo(currentUser.LoginName);
			foreach (SPRoleAssignment roleAssignment in userEffectivePermissionInfo.RoleAssignments)
			{
				SPRoleDefinitionBindingCollection roleDefinitionBindings = roleAssignment.RoleDefinitionBindings;
				foreach (SPRoleDefinition item2 in roleDefinitionBindings)
				{
					string item = item2.Type.ToString();
					if (!list.Contains(item))
					{
						list.Add(item);
					}
				}
			}
			return list;
		}
	}

	private static SPException GetInvalidRecipientsException(CultureInfo webCulture)
	{
		ClientServiceException ex = new ClientServiceException(SPResource.GetString(webCulture, "SendEmailInvalidRecipients"));
		ex.ErrorInformation = new ErrorInformation();
		ex.ErrorInformation.ErrorCode = -2130242040;
		ex.ErrorInformation.HttpStatusCode = HttpStatusCode.BadRequest;
		return new SPException(SPResource.GetString(webCulture, "SendEmailInvalidRecipients"), ex);
	}

	[ClientCallableMethod(Name = "SendEmail", OperationType = OperationType.Read, ClientLibraryTargets = (ClientLibraryTargets.DotNetFramework | ClientLibraryTargets.Silverlight | ClientLibraryTargets.RESTful))]
	internal static void SendEmail_Client(EmailProperties properties)
	{
		ULS.SendTraceTag(5902658u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Sending email via REST");
		FromAddressGenerator generateFromFunc = delegate(SPWeb web)
		{
			MailAddress result = null;
			try
			{
				SPPrincipalInfo sPPrincipalInfo = ResolvePrincipal(web, properties.From, SPPrincipalType.All, SPPrincipalSource.All, null, inputIsEmailOnly: false);
				if (sPPrincipalInfo != null && !string.IsNullOrEmpty(sPPrincipalInfo.Email))
				{
					result = new MailAddress(sPPrincipalInfo.Email, (sPPrincipalInfo.DisplayName != null) ? sPPrincipalInfo.DisplayName : "", Encoding.UTF8);
				}
			}
			catch (FormatException)
			{
				ULS.SendTraceTag(7419233u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Error building From address (not a recognized format or contains non-ASCII characters).");
			}
			return result;
		};
		SendEmail_ClientInternal(SPContext.Current.Web, properties, generateFromFunc);
	}

	private static void SendEmail_ClientInternal(SPWeb web, EmailProperties properties, FromAddressGenerator generateFromFunc)
	{
		if (web == null)
		{
			throw new SPException(SPResource.GetString("ContextWebNotFound"));
		}
		if (properties.To.Count == 0)
		{
			ULS.SendTraceTag(5902659u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Error sending mail: missing to field");
			throw GetInvalidRecipientsException(web.LanguageCulture);
		}
		web.CheckPermissions(SPBasePermissions.CreateAlerts);
		if (web.Site.WebApplication.OutboundMailServiceInstance == null || string.IsNullOrEmpty(web.Site.WebApplication.OutboundMailServiceInstance.Server.Address))
		{
			ULS.SendTraceTag(5902660u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Error sending mail: missing outbound mail service");
			throw new ConfigurationErrorsException();
		}
		Encoding uTF = Encoding.UTF8;
		try
		{
			uTF = Encoding.GetEncoding(web.Site.WebApplication.OutboundMailCodePage);
		}
		catch (ArgumentException)
		{
			uTF = Encoding.UTF8;
		}
		System.Net.Mail.MailMessage mm = new System.Net.Mail.MailMessage();
		try
		{
			List<string> list = new List<string>();
			List<string> list2 = new List<string>();
			ResolveAddressesForEmail(web, properties.To, delegate(MailAddress a)
			{
				mm.To.Add(a);
			}, list, list2);
			ResolveAddressesForEmail(web, properties.CC, delegate(MailAddress a)
			{
				mm.CC.Add(a);
			}, list, list2);
			ResolveAddressesForEmail(web, properties.BCC, delegate(MailAddress a)
			{
				mm.Bcc.Add(a);
			}, list, list2);
			if (mm.To.Count != 0 || mm.CC.Count != 0 || mm.Bcc.Count != 0)
			{
				MailAddress mailAddress = generateFromFunc(web);
				if (mailAddress == null)
				{
					mailAddress = new MailAddress(web.Site.WebApplication.OutboundMailSenderAddress, web.Title, Encoding.UTF8);
				}
				mm.From = mailAddress;
				mm.Subject = properties.Subject;
				mm.IsBodyHtml = true;
				mm.BodyEncoding = uTF;
				mm.SubjectEncoding = uTF;
				mm.Body = properties.Body;
				foreach (KeyValuePair<string, string> additionalHeader in properties.AdditionalHeaders)
				{
					mm.Headers[additionalHeader.Key] = additionalHeader.Value;
				}
				mm.Headers["SharePointSiteId"] = web.Site.ID.ToString("B");
				bool useEws = SPMailMessageHelper.IsEwsForSendEmail_ClientEnabled();
				SPMailMessageHelper.SendMailMessage(web.Site, mm, useEws);
			}
			else if (list.Count > 0 || list2.Count > 0)
			{
				ULS.SendTraceTag(5902661u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Error sending mail: invalid user count={0}, nonsite user count={1}", list.Count, list2.Count);
				throw GetInvalidRecipientsException(web.LanguageCulture);
			}
		}
		finally
		{
			if (mm != null)
			{
				((IDisposable)mm).Dispose();
			}
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void SendEmail(SPWeb web, string fromName, string to, string cc, string bcc, string subject, string body)
	{
		EmailProperties emailProperties = new EmailProperties();
		FromAddressGenerator generateFromFunc = (SPWeb currentWeb) => (!string.IsNullOrEmpty(fromName)) ? new MailAddress(currentWeb.Site.WebApplication.OutboundMailSenderAddress, fromName, Encoding.UTF8) : null;
		if (!string.IsNullOrEmpty(to))
		{
			emailProperties.To = new Collection<string>(to.Split(new char[1] { ';' }, StringSplitOptions.RemoveEmptyEntries));
		}
		if (!string.IsNullOrEmpty(cc))
		{
			emailProperties.CC = new Collection<string>(cc.Split(new char[1] { ';' }, StringSplitOptions.RemoveEmptyEntries));
		}
		if (!string.IsNullOrEmpty(bcc))
		{
			emailProperties.BCC = new Collection<string>(bcc.Split(new char[1] { ';' }, StringSplitOptions.RemoveEmptyEntries));
		}
		emailProperties.Subject = subject;
		emailProperties.Body = body;
		SendEmail_ClientInternal(web, emailProperties, generateFromFunc);
	}

	/// <summary>Sends the e-mail message to the specified address.</summary>
	/// <returns>If true, the e-mail is sent successfully; otherwise, false. </returns>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</param>
	/// <param name="fAppendHtmlTag">true to append an HTML tag to the message; otherwise, false.</param>
	/// <param name="fHtmlEncode">true to encode the message and replace characters in HTML tags with entities; otherwise, false.</param>
	/// <param name="to">The address to which to send the e-mail.</param>
	/// <param name="subject">A string that contains the subject for the e-mail message.</param>
	/// <param name="htmlBody">A string that contains the body of the e-mail message.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool SendEmail(SPWeb web, bool fAppendHtmlTag, bool fHtmlEncode, string to, string subject, string htmlBody)
	{
		return SendEmail(web, fAppendHtmlTag, fHtmlEncode, to, subject, htmlBody, appendFooter: false);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool SendEmail(SPWeb web, bool fAppendHtmlTag, bool fHtmlEncode, string to, string subject, string htmlBody, bool appendFooter)
	{
		MailMessage mailMessage = new MailMessage(fAppendHtmlTag, fHtmlEncode);
		mailMessage.Web = web;
		if (to != null)
		{
			mailMessage.To = to;
		}
		mailMessage.From = string.Empty;
		if (subject != null)
		{
			mailMessage.Subject = subject;
		}
		if (htmlBody != null)
		{
			mailMessage.Body = htmlBody;
		}
		mailMessage.AppendEmailFooter = appendFooter;
		return mailMessage.FSend();
	}

	internal static SPSite GetTenantAdminSite(SPSiteSubscription siteSubscription)
	{
		Guid tenantAdministrationSiteId = Guid.Empty;
		SPSite result = null;
		if (SPTenantAdmin.TryGetTenantAdministrationSiteGuid(siteSubscription, out tenantAdministrationSiteId))
		{
			result = new SPSite(tenantAdministrationSiteId);
		}
		return result;
	}

	internal static void RecordFolderCreated()
	{
		SPReliabilityMonitorBase.WriteUsageTag(8693641u, "New folder created");
	}

	internal static void SetupOverQuotaWorkItem(SPWeb web)
	{
		if (web == null)
		{
			return;
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(web.Site.ID);
			using SPWeb sPWeb = sPSite.OpenWeb(web.ID);
			try
			{
				SPQuota quota = sPSite.Quota;
				SPSite.UsageInfo usage = sPSite.Usage;
				DateTime utcNow = DateTime.UtcNow;
				SPWorkItemCollection sPWorkItemCollection = new SPWorkItemCollection(sPSite, SPOverQuotaSingleMessageJobDefinition.OverQuotaWorkItemType);
				uint pdwColCount = 0u;
				uint pdwRowCount = 0u;
				object pvarWorkItems = null;
				sPWorkItemCollection.GetAllWorkItems = true;
				sPSite.GetWorkItems(sPWorkItemCollection, out pdwColCount, out pdwRowCount, out pvarWorkItems);
				if (pdwRowCount == 0)
				{
					sPSite.AddWorkItem(sPSite.ID, utcNow, SPOverQuotaSingleMessageJobDefinition.OverQuotaWorkItemType, sPWeb.ID, sPSite.ID, 1, fSetWebId: false, Guid.Empty, Guid.Empty, sPWeb.CurrentUser.ID, null, usage.Storage + SPOverQuotaSingleMessageJobDefinition.TextPayLoadDelimiter.ToString() + quota.StorageMaximumLevel, Guid.Empty);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(3503641u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Cannot add over quota initial email site work item for site:{0}, error message: {1}", sPSite.Url, ex.Message);
			}
		});
	}

	private static string FoldEmailHeader(string headerValue, string headerName, bool isAddressField)
	{
		if (headerValue.Length + headerName.Length + 2 <= 998)
		{
			return headerValue;
		}
		int num = 998 - headerName.Length - 2;
		StringBuilder stringBuilder = new StringBuilder();
		int num2 = 0;
		while (num2 < headerValue.Length)
		{
			if (num2 + num >= headerValue.Length)
			{
				stringBuilder.Append(headerValue, num2, headerValue.Length - num2);
				break;
			}
			int num3 = headerValue.IndexOf("\r\n", num2, num);
			if (num3 == -1)
			{
				num3 = headerValue.IndexOf("\n\r", num2, num);
			}
			if (num3 != -1)
			{
				stringBuilder.Append(headerValue, num2, num3 + 2);
				num2 += num3 + 2;
				continue;
			}
			string value = "\r\n";
			num3 = -1;
			if (isAddressField)
			{
				num3 = headerValue.LastIndexOfAny(new char[2] { ',', ';' }, num2 + num, num);
				if (num3 != -1)
				{
					num3++;
					if (num3 + 1 < headerValue.Length && headerValue[num3] != ' ')
					{
						value = "\r\n ";
					}
				}
			}
			if (num3 == -1)
			{
				num3 = headerValue.LastIndexOf(' ', num2 + num, num);
			}
			if (num3 == -1)
			{
				stringBuilder.Append(headerValue, num2, num);
				num2 += num;
			}
			else
			{
				stringBuilder.Append(headerValue, num2, num3 - num2);
				stringBuilder.Append(value);
				num2 = num3;
			}
			num = 998;
		}
		return stringBuilder.ToString();
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool SendEmail(SPWeb web, string replyTo, string[] to, string[] cc, string[] bcc, string subject, StringDictionary additionalHeaders, string htmlBody, IEnumerable<AttachedEmailResourceDefinition> attachments, IEnumerable<EmbeddedEmailResourceDefinition> embeddedResources)
	{
		bool flag = false;
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		SPSite site = web.Site;
		Encoding encoding = Encoding.GetEncoding(site.WebApplication.OutboundMailCodePage);
		using System.Net.Mail.MailMessage mailMessage = SPMailMessageHelper.CreateMailMessage(replyTo, to, cc, bcc, additionalHeaders, subject, htmlBody, encoding, attachments, embeddedResources);
		return SPMailMessageHelper.TrySendMailMessage(site, mailMessage);
	}

	/// <param name="web"></param>
	/// <param name="messageHeaders"></param>
	/// <param name="messageBody"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool SendEmail(SPWeb web, StringDictionary messageHeaders, string messageBody)
	{
		return SendEmail(web, messageHeaders, messageBody, appendFooter: false);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool SendEmail(SPWeb web, StringDictionary messageHeaders, string messageBody, bool appendFooter)
	{
		string text = null;
		string bstrFrom = null;
		string text2 = null;
		string bstrContentType = null;
		string text3 = null;
		string text4 = null;
		bool result = false;
		int num = 0;
		string[] ppsaOtherHeaderNames = null;
		string[] ppsaOtherHeaderValues = null;
		if (messageHeaders != null)
		{
			num = messageHeaders.Count;
			if (messageHeaders.ContainsKey("to"))
			{
				num--;
			}
			text = messageHeaders["to"];
			if (text != null)
			{
				text = FoldEmailHeader(text, "to", isAddressField: true);
			}
			bool flag = false;
			if (messageHeaders.ContainsKey("from"))
			{
				num--;
			}
			bstrFrom = messageHeaders["from"];
			if (bstrFrom != null)
			{
				flag = RemoveFriendlyNameFromEmailAddress(ref bstrFrom);
				if (flag)
				{
					num++;
				}
				bstrFrom = FoldEmailHeader(bstrFrom, "from", isAddressField: true);
			}
			else
			{
				if (web == null || web.CurrentUser == null)
				{
					throw new ArgumentNullException("web");
				}
				bstrFrom = web.CurrentUser.Email;
			}
			if (messageHeaders.ContainsKey("subject"))
			{
				num--;
			}
			text2 = messageHeaders["subject"];
			if (text2 != null)
			{
				text2 = FoldEmailHeader(text2, "subject", isAddressField: false);
			}
			if (messageHeaders.ContainsKey("content-type"))
			{
				num--;
			}
			bstrContentType = messageHeaders["content-type"];
			bstrContentType = ((bstrContentType == null) ? "text/html" : FoldEmailHeader(bstrContentType, "content-type", isAddressField: false));
			if (messageHeaders.ContainsKey("cc"))
			{
				num--;
			}
			text3 = messageHeaders["cc"];
			if (text3 != null)
			{
				text3 = FoldEmailHeader(text3, "cc", isAddressField: true);
			}
			if (messageHeaders.ContainsKey("bcc"))
			{
				num--;
			}
			text4 = messageHeaders["bcc"];
			if (text4 != null)
			{
				text4 = FoldEmailHeader(text4, "bcc", isAddressField: true);
			}
			if (num > 0)
			{
				int num2 = 0;
				ppsaOtherHeaderNames = new string[num];
				ppsaOtherHeaderValues = new string[num];
				foreach (DictionaryEntry messageHeader in messageHeaders)
				{
					string text5 = (string)messageHeader.Key;
					string headerValue = (string)messageHeader.Value;
					if (text5 != "to" && (flag || text5 != "from") && text5 != "subject" && text5 != "content-type" && text5 != "cc" && text5 != "bcc")
					{
						ppsaOtherHeaderNames[num2] = text5;
						ppsaOtherHeaderValues[num2] = FoldEmailHeader(headerValue, text5, isAddressField: false);
						num2++;
					}
				}
			}
		}
		try
		{
			SPWeb sPWeb;
			SPSite sPSite;
			if (HttpContext.Current != null)
			{
				sPWeb = SPControl.GetContextWeb(HttpContext.Current);
				sPSite = SPControl.GetContextSite(HttpContext.Current);
			}
			else
			{
				sPWeb = web;
				sPSite = web.Site;
			}
			string serverRelativeUrl = sPWeb.ServerRelativeUrl;
			serverRelativeUrl = GetFullUrl(sPWeb.Site, serverRelativeUrl);
			try
			{
				sPSite.Request.SendMail(serverRelativeUrl, bstrFrom, text, text2, bstrContentType, text3, text4, ref ppsaOtherHeaderNames, ref ppsaOtherHeaderValues, appendFooter, messageBody);
				result = true;
			}
			catch (Exception)
			{
				ULS.SendTraceTag(2429507u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPUtility.SendEmail: Unmanaged SPRequest.SendMail failed");
			}
		}
		catch (Exception)
		{
			ULS.SendTraceTag(2429508u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPUtility.SendEmail: Exception thrown while preparing to call unmanaged SPRequest.SendMail");
		}
		return result;
	}

	private static bool RemoveFriendlyNameFromEmailAddress(ref string emailAddress)
	{
		int num = emailAddress.LastIndexOf('<');
		if (num >= 0)
		{
			int num2 = emailAddress.LastIndexOf('>');
			if (num2 > num)
			{
				emailAddress = emailAddress.Substring(num + 1, num2 - num - 1);
				return true;
			}
		}
		return false;
	}

	public static string GetMimeTypeFromExtension(string extension)
	{
		string text = string.Empty;
		if (!string.IsNullOrEmpty(extension))
		{
			extension = extension.ToLowerInvariant();
			if (!extension.StartsWith(".", StringComparison.OrdinalIgnoreCase))
			{
				extension = "." + extension.ToLowerInvariant();
			}
			try
			{
				using (SecurityContext.RevertToSelf())
				{
					using RegistryKey registryKey = Registry.ClassesRoot.OpenSubKey(extension, writable: false);
					if (registryKey != null)
					{
						object value = registryKey.GetValue("Content Type", null);
						if (value != null && value.GetType() == typeof(string))
						{
							text = value.ToString();
						}
					}
				}
			}
			catch
			{
				throw;
			}
			if (string.IsNullOrEmpty(text))
			{
				text = MimeTypesIndex[extension] as string;
			}
		}
		return text;
	}

	/// <summary>Changes an account password for the specified SharePoint site.</summary>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</param>
	/// <param name="loginName">A string that contains the user name of the user.</param>
	/// <param name="oldPassword">A string that contains the old password.</param>
	/// <param name="newPassword">A string that contains the new password.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void ChangeAccountPassword(SPWeb web, string loginName, string oldPassword, string newPassword)
	{
		if (string.IsNullOrEmpty(loginName))
		{
			throw new ArgumentNullException("loginName");
		}
		if (web == null || web.Request == null || web.Site == null || web.Site.WebApplication == null || web.Site.WebApplication.Farm == null || web.Site.WebApplication.Farm.Services == null || web.SiteUsers == null)
		{
			throw new ArgumentNullException("web");
		}
		SPWebService value = web.Site.WebApplication.Farm.Services.GetValue<SPWebService>();
		if (!web.IsADAccountCreationMode)
		{
			throw new NotSupportedException();
		}
		string[] array = loginName.Split('\\');
		if (array.Length == 2 && !StsCompareStrings(array[0], value.ActiveDirectoryDomain))
		{
			throw new SPException($"{loginName} is not a valid user in the {value.ActiveDirectoryDomain} domain.");
		}
		if (web.SiteUsers[loginName].LoginName != null)
		{
			web.Request.ChangeAccountPassword(value.ActiveDirectoryDomain, value.ActiveDirectoryOrganizationalUnit, web.Url, loginName, oldPassword, newPassword);
		}
	}

	/// <summary>Returns the absolute Universal Resource Locator (URL) for the virtual server that contains the specified site.</summary>
	/// <returns>A string that contains the absolute URL for the virtual server. </returns>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</param>
	/// <param name="url">A string that contains the absolute URL for the site.</param>
	public static string MapWebURLToVirtualServerURL(SPWeb web, string url)
	{
		if (web == null || web.Site == null || web.Site.Url == null)
		{
			throw new ArgumentNullException("web");
		}
		string url2 = web.Url;
		if (!url.StartsWith(web.Url))
		{
			return url;
		}
		string text = web.Site.ServerRelativeUrl;
		if (text == "/")
		{
			text = string.Empty;
		}
		int num = web.Site.Url.Length - text.Length;
		string text2 = url2.Substring(num, url2.Length - num);
		if (text2.Length > 0)
		{
			url = url.Remove(num, text2.Length);
		}
		return url;
	}

	/// <summary>Returns the absolute Universal Resource Locator (URL) for the specified server-relative URL.</summary>
	/// <returns>A string that contains the absolute URL. </returns>
	/// <param name="Site">A <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the site.</param>
	/// <param name="WebUrl">A string that contains the server-relative URL. For example, /[sites/]//. For information about the usage of URLs in Windows SharePoint Services, see Forms of URL Strings.</param>
	public static string GetFullUrl(SPSite Site, string WebUrl)
	{
		string text = string.Empty;
		if (Site == null)
		{
			throw new ArgumentNullException("Site");
		}
		if ((StsCompareStrings(Site.Protocol, "http:") && Site.Port != 80) || (StsCompareStrings(Site.Protocol, "https:") && Site.Port != 443))
		{
			text = ":" + Site.Port;
		}
		if (WebUrl == "/")
		{
			return Site.Protocol + "//" + Site.HostName + text;
		}
		return Site.Protocol + "//" + Site.HostName + text + WebUrl;
	}

	/// <param name="web"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static string GetAllAuthenticatedUsers(SPWeb web)
	{
		if (web == null || web.Request == null)
		{
			return string.Empty;
		}
		return web.Request.GetAllAuthenticatedUsersString();
	}

	/// <summary>Converts the specified date from the International Organization for Standardization (ISO) Gregorian format to the ISO International format.</summary>
	/// <returns>A string that contains the date in ISO International format. </returns>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</param>
	/// <param name="strISODate">A string that contains the date to convert in ISO Gregorian format.</param>
	/// <param name="iCalType">A 32-bit integer that specifies a <see cref="T:Microsoft.SharePoint.SPCalendarType" /> value.</param>
	public static string GregorianISOToIntlISODate(SPWeb web, string strISODate, int iCalType)
	{
		if (web == null || web.Request == null)
		{
			throw new ArgumentNullException("web");
		}
		return web.Request.GregorianISOToIntlISODate(web.Url, strISODate, iCalType);
	}

	/// <param name="web"></param>
	/// <param name="lcid"></param>
	public static bool IsRightToLeft(SPWeb web, uint lcid)
	{
		int plValue = 0;
		if (web == null || web.Request == null)
		{
			throw new ArgumentNullException("web");
		}
		web.Request.GetLanguageAttributes(lcid, out plValue);
		if ((plValue & 2) == 0)
		{
			return false;
		}
		return true;
	}

	public static bool TryGetLanguageAndRegionSettingsEditorUrl(SPUser user, SPWeb web, string source, out Uri editorUri)
	{
		editorUri = null;
		if (web == null)
		{
			ULS.SendTraceTag(2372803u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "UserProfileGlobal.GetUserSettingsProviderEditorUri failed because the supplied web was null.");
			return false;
		}
		SPUserSettingsProvider userSettingsProvider = web.Site.WebApplication.UserSettingsProvider;
		string empty = string.Empty;
		Uri result = null;
		if (Uri.TryCreate(source, UriKind.RelativeOrAbsolute, out result) && !result.IsAbsoluteUri)
		{
			string uriString = web.Site.MakeFullUrl(source);
			if (!Uri.TryCreate(uriString, UriKind.Absolute, out result))
			{
				ULS.SendTraceTag(2372804u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "UserProfileGlobal.GetUserSettingsProviderEditorUri: Could not create absolute URI from source {0}.", new object[1] { source }));
			}
		}
		if (user != null && ContextCompatibilityLevel >= 15 && userSettingsProvider != null && userSettingsProvider.IsValid())
		{
			object providerContext = userSettingsProvider.GetProviderContext(user);
			empty = userSettingsProvider.GetUserSettingsEditorUri(providerContext, user, result);
			if (userSettingsProvider.ProviderIdentifier.Equals(new Guid("234bf0ed-70db-4158-a332-4dfd683b4148")))
			{
				empty = SPUtilityInternal.AppendQueryStringParameterToUrl(empty, "Section", "LanguageAndRegion");
			}
		}
		else
		{
			empty = ConcatUrls(web.ServerRelativeUrl, ConcatUrls(ContextLayoutsFolder, "regionalsetng.aspx?type=user"));
			if (result != null)
			{
				empty = empty + "&Source=" + SPHttpUtility.UrlKeyValueEncode(result.ToString());
			}
		}
		if (!Uri.TryCreate(empty, UriKind.RelativeOrAbsolute, out editorUri))
		{
			ULS.SendTraceTag(2372805u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "UserProfileGlobal.GetUserSettingsProviderEditorUri: Failed to create result Uri from string {0}.", new object[1] { empty }));
			return false;
		}
		return true;
	}

	/// <param name="web"></param>
	/// <param name="lcid"></param>
	public static bool IsEastAsia(SPWeb web, uint lcid)
	{
		int plValue = 0;
		if (web == null || web.Request == null)
		{
			throw new ArgumentNullException("web");
		}
		web.Request.GetLanguageAttributes(lcid, out plValue);
		if ((plValue & 4) == 0)
		{
			return false;
		}
		return true;
	}

	internal static string FormatDateTime(SPDateFormat dtfmt, DateTime dt, SPWeb web, string szValue)
	{
		string result = string.Empty;
		try
		{
			SPRegionalSettings sPRegionalSettings = ((web.CurrentUser == null || web.CurrentUser.RegionalSettings == null) ? web.RegionalSettings : web.CurrentUser.RegionalSettings);
			if (dtfmt == SPDateFormat.ISO8601)
			{
				result = CreateISO8601DateTimeFromSystemDateTime(sPRegionalSettings.TimeZone.LocalTimeToUTC(dt));
			}
			else if (sPRegionalSettings.CalendarType == 8 && dt == DateTime.MinValue)
			{
				if (!string.IsNullOrEmpty(szValue))
				{
					string[] array = szValue.Split(' ');
					if (array.Length >= 6)
					{
						switch (dtfmt)
						{
						case SPDateFormat.DateOnly:
							result = array[1] + " " + array[2] + " " + array[3];
							break;
						case SPDateFormat.MonthDayOnly:
							result = array[2] + " " + array[1];
							break;
						case SPDateFormat.MonthYearOnly:
							result = array[2] + " " + array[3];
							break;
						case SPDateFormat.TimeOnly:
							result = array[4] + " " + array[5];
							break;
						case SPDateFormat.ISO8601:
							break;
						}
					}
				}
			}
			else
			{
				result = FormatDate(web, dt, dtfmt, toWebLocalTime: false).Trim();
			}
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(1070291u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Failed to render a date value({0}):\n{1}", dt, ex.StackTrace);
		}
		return result;
	}

	[ClientCallable(Name = "FormatDateTime", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	internal static string FormatDateTime_Client(SPWeb web, DateTime datetime, SPDateFormat format)
	{
		if (web == null)
		{
			throw GetStandardArgumentNullException("web");
		}
		bool toWebLocalTime = datetime.Kind == DateTimeKind.Utc;
		return FormatDate(web, datetime, format, toWebLocalTime);
	}

	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool IsUserLicensedForEntityInContext(string licensableEntity)
	{
		if (string.IsNullOrEmpty(licensableEntity))
		{
			throw GetStandardArgumentNullException("licensableEntity");
		}
		SPWebApplication context = SPWebApplication.Context;
		if (context == null)
		{
			throw new InvalidOperationException();
		}
		return context.IsUserLicensedForEntity(licensableEntity);
	}

	internal static string FormatDate(SPWeb web, DateTime date, SPDateFormat fmt, bool toWebLocalTime)
	{
		SPContext context = SPContext.GetContext(web);
		return FormatDate(web, date, (SPCalendarType)context.RegionalSettings.CalendarType, fmt, toWebLocalTime);
	}

	/// <summary>Converts the specified date and time value to an SPDateFormat format.</summary>
	/// <returns>A string that contains the reformatted date and time value. </returns>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</param>
	/// <param name="date">A System.DateTime object that represents the value to convert.</param>
	/// <param name="fmt">A <see cref="T:Microsoft.SharePoint.Utilities.SPDateFormat" /> value that specifies the new format.</param>
	public static string FormatDate(SPWeb web, DateTime date, SPDateFormat fmt)
	{
		return FormatDate(web, date, fmt, toWebLocalTime: true);
	}

	internal static string FormatDate(SPWeb web, DateTime date, SPCalendarType calendarType, SPDateFormat fmt, bool toWebLocalTime)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (fmt == SPDateFormat.MonthDayOnly || fmt == SPDateFormat.LongDate || fmt == SPDateFormat.UnknownFormat)
		{
			SPContext context = SPContext.GetContext(web);
			return FormatDate(context, date, calendarType, fmt, toWebLocalTime);
		}
		return web.Request.FormatDateAsStringCore(web.Url, date, (short)calendarType, (int)fmt, toWebLocalTime);
	}

	private static string FormatDate(SPContext context, DateTime date, SPCalendarType calendarType, SPDateFormat fmt, bool toWebLocalTime)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (toWebLocalTime)
		{
			date = context.RegionalSettings.TimeZone.UTCToLocalTime(date);
		}
		SimpleDate di = new SimpleDate(date.Year, date.Month, date.Day);
		if (SPCalendarType.Gregorian != calendarType)
		{
			int jDay = SPIntlCal.LocalToJulianDay(SPCalendarType.Gregorian, ref di);
			SPIntlCal.JulianDayToLocal(calendarType, jDay, ref di);
		}
		if (fmt == SPDateFormat.MonthDayOnly)
		{
			if (context.Web != null && (context.Web.WebTemplateId == 9 || context.Web.Features.GetFeature(BlogFeatureId) != null))
			{
				context.RegionalSettings.DateOptions.MonthDayPattern = ((context.Web.UIVersion == 4) ? "MMMM dd" : "MMM dd");
			}
			return context.RegionalSettings.DateOptions.GetMonthDayDateString(di);
		}
		return context.RegionalSettings.DateOptions.GetDowLongDateString(di);
	}

	/// <param name="web"></param>
	/// <param name="stDateTime"></param>
	/// <param name="format"></param>
	/// <param name="bToUTC"></param>
	public static DateTime ParseDate(SPWeb web, string stDateTime, SPDateFormat format, bool bToUTC)
	{
		SPContext context = SPContext.GetContext(web);
		return ParseDate(web, context.RegionalSettings.DateOptions, stDateTime, format, bToUTC);
	}

	internal static DateTime ParseDate(SPWeb web, DateOptions spDateOptions, string stDateTime, SPDateFormat format, bool bToUTC)
	{
		DateTime dtTime = DateTime.MaxValue;
		string text = "";
		SPContext context = SPContext.GetContext(web);
		string inputDate;
		string stTime;
		SimpleDate selectedDate;
		switch (format)
		{
		case SPDateFormat.TimeOnly:
			text = (context.RegionalSettings.Time24 ? spDateOptions.TimePattern24Hour : spDateOptions.TimePattern12Hour);
			spDateOptions.ParseTime(stDateTime, text, ref dtTime);
			break;
		case SPDateFormat.DateTime:
		{
			bool time = context.RegionalSettings.Time24;
			string timeSeparator = context.RegionalSettings.TimeSeparator;
			text = (time ? spDateOptions.TimePattern24Hour : spDateOptions.TimePattern12Hour);
			int num = 0;
			if (text[0] == 't')
			{
				if (stDateTime.IndexOf(spDateOptions.AMDesignator, StringComparison.Ordinal) >= 0)
				{
					num = stDateTime.IndexOf(spDateOptions.AMDesignator, StringComparison.Ordinal);
				}
				else
				{
					if (stDateTime.IndexOf(spDateOptions.PMDesignator, StringComparison.Ordinal) < 0)
					{
						return DateTime.MaxValue;
					}
					num = stDateTime.IndexOf(spDateOptions.PMDesignator, StringComparison.Ordinal);
				}
				while (stDateTime[num--] != ' ')
				{
				}
			}
			else if ((num = stDateTime.IndexOf(timeSeparator, StringComparison.Ordinal)) >= 0)
			{
				while (stDateTime[num--] != ' ')
				{
				}
			}
			inputDate = stDateTime.Substring(0, num + 1);
			stTime = stDateTime.Substring(num + 2, stDateTime.Length - num - 2);
			goto IL_015e;
		}
		case SPDateFormat.DateOnly:
			inputDate = stDateTime;
			stTime = "";
			goto IL_015e;
		case SPDateFormat.MonthDayOnly:
			if (spDateOptions.ParseMonthDayDate(stDateTime, out selectedDate) && SPIntlCal.IsLocalDateValid(spDateOptions.CalendarType, ref selectedDate, context.RegionalSettings.AdjustHijriDays))
			{
				if (spDateOptions.CalendarType != SPCalendarType.Gregorian)
				{
					int jDay = SPIntlCal.LocalToJulianDay(spDateOptions.CalendarType, ref selectedDate, context.RegionalSettings.AdjustHijriDays);
					SPIntlCal.JulianDayToLocal(SPCalendarType.Gregorian, jDay, ref selectedDate);
				}
				dtTime = new DateTime(selectedDate.Year, selectedDate.Month, selectedDate.Day);
			}
			break;
		case SPDateFormat.ISO8601:
			dtTime = CreateSystemDateTimeFromXmlDataDateTimeFormat(stDateTime, fPreserveMilliseconds: true);
			break;
		case SPDateFormat.UnknownFormat:
			{
				spDateOptions.ParseDateTimeWithDotNet(stDateTime, out dtTime);
				break;
			}
			IL_015e:
			if (spDateOptions.ParseShortDate(inputDate, out selectedDate) && SPIntlCal.IsLocalDateValid(spDateOptions.CalendarType, ref selectedDate, context.RegionalSettings.AdjustHijriDays))
			{
				if (spDateOptions.CalendarType != SPCalendarType.Gregorian)
				{
					int jDay2 = SPIntlCal.LocalToJulianDay(spDateOptions.CalendarType, ref selectedDate, context.RegionalSettings.AdjustHijriDays);
					SPIntlCal.JulianDayToLocal(SPCalendarType.Gregorian, jDay2, ref selectedDate);
				}
				dtTime = new DateTime(selectedDate.Year, selectedDate.Month, selectedDate.Day);
				if (format == SPDateFormat.DateTime)
				{
					spDateOptions.ParseTime(stTime, text, ref dtTime);
				}
			}
			break;
		}
		if (dtTime == DateTime.MaxValue)
		{
			DateTime minDate = DateTime.MinValue;
			DateTime maxDate = DateTime.MaxValue;
			SPSharedDateUtils.ComputeMinMaxDateTime(ref minDate, ref maxDate, spDateOptions.CalendarType);
			string text2 = SPSharedDateUtils.ComputeDateRangeString(spDateOptions, minDate);
			string text3 = SPSharedDateUtils.ComputeDateRangeString(spDateOptions, maxDate);
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, SPResource.GetString(CultureInfo.CurrentCulture, "ErrorMessageValidatorRange"), new object[2] { text2, text3 }));
		}
		if (bToUTC)
		{
			dtTime = context.RegionalSettings.TimeZone.LocalTimeToUTC(dtTime);
		}
		return dtTime;
	}

	internal static DateTime ComputeUniqueFieldDateTime(SPList list, SPField fld, SPItem item, SPControlMode mode, SPRegionalSettings settings)
	{
		if (mode != SPControlMode.Display && list != null && list.BaseTemplate == SPListTemplateType.Posts && fld != null && fld.InternalName.Equals("PublishedDate"))
		{
			bool flag = false;
			if (mode != SPControlMode.New && item is SPListItem sPListItem)
			{
				flag = sPListItem.HasPublishedVersion;
			}
			if (!flag)
			{
				return DateTime.UtcNow;
			}
		}
		if (mode == SPControlMode.New)
		{
			if (list != null && list.BaseTemplate == SPListTemplateType.CallTrack && fld != null && fld.InternalName.Equals("CallTime"))
			{
				DateTime utcNow = DateTime.UtcNow;
				return new DateTime(utcNow.Year, utcNow.Month, utcNow.Day, utcNow.Hour, utcNow.Minute - utcNow.Minute % 5, 0);
			}
			if (list != null && list.BaseTemplate == SPListTemplateType.Circulation && fld != null && fld.InternalName.Equals("DueDate"))
			{
				DateTime now = DateTime.Now;
				DateTime date = new DateTime(now.Year, now.Month, now.Day, settings.WorkDayEndHour / 60, 0, 0).AddDays(7.0);
				SPTimeZone timeZone = settings.TimeZone;
				return timeZone.LocalTimeToUTC(date);
			}
		}
		return DateTime.MinValue;
	}

	/// <summary>Creates a System.DateTime object from the specified strings containing date and time values.</summary>
	/// <returns>A System.DateTime object that contains the date and time. </returns>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site in which the date and time value is used.</param>
	/// <param name="stDate">A string that contains the date.</param>
	/// <param name="stTime">A string that contains the time.</param>
	/// <param name="bToUTC">true to convert data and time strings into a System.DateTime object in Coordinated Universal Time (UTC) time; false to convert the strings into a System.DateTime object in local time for the site.</param>
	public static DateTime ParseDate(SPWeb web, string stDate, string stTime, bool bToUTC)
	{
		DateTime dtTime = DateTime.MaxValue;
		SPContext context = SPContext.GetContext(web);
		if (!string.IsNullOrEmpty(stDate))
		{
			dtTime = ParseDate(web, stDate, SPDateFormat.DateOnly, bToUTC: false);
		}
		if (!string.IsNullOrEmpty(stTime))
		{
			DateOptions dateOptions = new DateOptions(context.RegionalSettings.LocaleId.ToString(CultureInfo.InvariantCulture), (SPCalendarType)context.RegionalSettings.CalendarType, null, null, context.RegionalSettings.AdjustHijriDays.ToString(CultureInfo.InvariantCulture), null, null);
			dateOptions.ParseTime(stTime, dateOptions.TimePattern24Hour, ref dtTime);
		}
		if (bToUTC && dtTime != DateTime.MaxValue)
		{
			dtTime = context.RegionalSettings.TimeZone.LocalTimeToUTC(dtTime);
		}
		return dtTime;
	}

	/// <summary>Returns an example of the format that is used for dates in the specified site.</summary>
	/// <returns>A string that represents the date format that is used in the site. </returns>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</param>
	/// <param name="stYearLabel">A string that contains a number representing a sample year.</param>
	/// <param name="stMonthLabel">A string that contains a number representing a sample month.</param>
	/// <param name="stDayLabel">A string that contains a number representing a sample day.</param>
	public static string GetExampleDateFormat(SPWeb web, string stYearLabel, string stMonthLabel, string stDayLabel)
	{
		SPContext context = SPContext.GetContext(web);
		string dateSeparator = context.RegionalSettings.DateSeparator;
		SPCalendarOrderType dateFormat = (SPCalendarOrderType)context.RegionalSettings.DateFormat;
		string result = "";
		switch (dateFormat)
		{
		case SPCalendarOrderType.DMY:
			result = stDayLabel + dateSeparator + stMonthLabel + dateSeparator + stYearLabel;
			break;
		case SPCalendarOrderType.YMD:
			result = stYearLabel + dateSeparator + stMonthLabel + dateSeparator + stDayLabel;
			break;
		case SPCalendarOrderType.MDY:
			result = stMonthLabel + dateSeparator + stDayLabel + dateSeparator + stYearLabel;
			break;
		}
		return result;
	}

	/// <summary>Returns the minimum year that can be represented in calendars.</summary>
	/// <returns>A 32-bit integer that represents the year. </returns>
	/// <param name="iCalType">A 32-bit integer that represents a <see cref="T:Microsoft.SharePoint.SPCalendarType" /> value.</param>
	public static int GetCalendarYearMin(int iCalType)
	{
		int result = 1900;
		switch ((SPCalendarType)iCalType)
		{
		case SPCalendarType.Hijri:
			result = 1319;
			break;
		case SPCalendarType.Thai:
			result = 2444;
			break;
		case SPCalendarType.Hebrew:
			result = 5662;
			break;
		case SPCalendarType.SakaEra:
			result = 1823;
			break;
		}
		return result;
	}

	/// <summary>Returns the maximum year that can be represented in calendars.</summary>
	/// <returns>A 32-bit integer that represents the year. </returns>
	/// <param name="iCalType">A 32-bit integer that represents a <see cref="T:Microsoft.SharePoint.SPCalendarType" /> value.</param>
	public static int GetCalendarYearMax(int iCalType)
	{
		int result = 9999;
		switch ((SPCalendarType)iCalType)
		{
		case SPCalendarType.Hijri:
			result = 3481;
			break;
		case SPCalendarType.Thai:
			result = 5043;
			break;
		case SPCalendarType.Hebrew:
			result = 5998;
			break;
		case SPCalendarType.SakaEra:
			result = 3920;
			break;
		}
		return result;
	}

	internal static string BitsToString(short bits, int len)
	{
		string text = string.Empty;
		for (int i = 0; i < len; i++)
		{
			text = ((((bits >> i) & 1) > 0) ? "1" : "0") + text;
		}
		return text;
	}

	internal static bool ParseBoolean(object value)
	{
		try
		{
			if (value == null)
			{
				return false;
			}
			if (value is string text)
			{
				if (text.Length <= 0)
				{
					return false;
				}
				if (string.Compare(text, "1", StringComparison.Ordinal) == 0)
				{
					return true;
				}
				if (string.Compare(text, "0", StringComparison.Ordinal) == 0)
				{
					return false;
				}
			}
			return Convert.ToBoolean(value, CultureInfo.InvariantCulture);
		}
		catch (FormatException)
		{
			return false;
		}
	}

	internal static string EnsureValidString(string value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		return value;
	}

	/// <summary>Requests a user name and password, and then opens the Error page for an access denied exception so that the user must request access to the site or list from the owner.</summary>
	/// <param name="ex">A System.Exception object that represents the exception.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void SendAccessDeniedHeader(Exception ex)
	{
		HttpContext current = HttpContext.Current;
		if (current == null)
		{
			throw ex;
		}
		SPUtilityInternal.Send401(current);
	}

	private static void RedirectToAccessDeniedPage(HttpContext context)
	{
		HttpRequest request = context.Request;
		SPWeb contextWeb = SPControl.GetContextWeb(context);
		SPSite site = contextWeb.Site;
		SPObjectType objType = SPObjectType.Web;
		string strObject = null;
		string strListItemId = null;
		SPMonitoredScope current = SPMonitoredScope.Current;
		if (context.Items["CatchAccessDeniedType"] != null)
		{
			objType = (SPObjectType)context.Items["CatchAccessDeniedType"];
		}
		if (context.Items["CatchAccessDeniedName"] != null)
		{
			strObject = (string)context.Items["CatchAccessDeniedName"];
		}
		StringBuilder stringBuilder = new StringBuilder("AccessDenied.aspx");
		if (request.HttpMethod == "GET")
		{
			stringBuilder.Append("?");
			stringBuilder.Append("Source");
			stringBuilder.Append("=");
			stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(site.MakeFullUrl(request.RawUrl)));
			if (current != null)
			{
				stringBuilder.Append("&");
				stringBuilder.Append("correlation");
				stringBuilder.Append("=");
				stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(current.Id.ToString()));
			}
			if (objType == SPObjectType.List && context.Items["AccessDeniedOnDiffWeb"] != null && (bool)context.Items["AccessDeniedOnDiffWeb"])
			{
				strObject = (string)context.Items["AccessDeniedAgainstExternalListId"];
			}
			else if (contextWeb.Site.WebApplication.RequestAccessEnabled)
			{
				FindObjectAccessed(contextWeb, site, out objType, out strObject, out strListItemId);
			}
			FixRedirectUrlForAccessRequests(objType, strObject, strListItemId, stringBuilder);
		}
		else if (current != null)
		{
			stringBuilder.Append("?");
			stringBuilder.Append("correlation");
			stringBuilder.Append("=");
			stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(current.Id.ToString()));
		}
		ULSCat msoulscat_WSS_Security = ULSCat.msoulscat_WSS_Security;
		if (ULS.ShouldTrace(msoulscat_WSS_Security, ULSTraceLevel.Verbose))
		{
			string text = StackTraceString(1);
			ULS.SendTraceTag(946303793u, ULSCat.msoulscat_WSS_Security, ULSTraceLevel.Verbose, "Access Denied for {0}. StackTrace: {1}", request.RawUrl, text);
		}
		if (context.Items["AccessDeniedOnDiffWeb"] != null && (bool)context.Items["AccessDeniedOnDiffWeb"])
		{
			string value = (string)context.Items["AccessDeniedAgainstExternalWebId"];
			string value2 = (string)context.Items["AccessDeniedAgainstExternalListId"];
			if (!string.IsNullOrEmpty(value) && !string.IsNullOrEmpty(value2))
			{
				SPWeb rootWeb = site.RootWeb;
				if (rootWeb != null)
				{
					stringBuilder.Insert(0, GetWebLayoutsFolder(rootWeb));
					Redirect(stringBuilder.ToString(), SPRedirectFlags.Static, context);
				}
			}
		}
		else
		{
			Redirect(stringBuilder.ToString(), SPRedirectFlags.RelativeToLayoutsPage, context);
		}
	}

	private static void FixRedirectUrlForAccessRequests(SPObjectType objType, string strObject, string strListItemId, StringBuilder redirectUrl)
	{
		if (objType == SPObjectType.List && !string.IsNullOrEmpty(strObject))
		{
			string format = "&Type=list&name={0}";
			redirectUrl.AppendFormat(CultureInfo.InvariantCulture, format, new object[1] { SPHttpUtility.UrlKeyValueEncode(strObject) });
		}
		else if (objType == SPObjectType.Item && !string.IsNullOrEmpty(strObject) && !string.IsNullOrEmpty(strListItemId))
		{
			string format2 = "&Type=item&name={0}&listItemId={1}";
			redirectUrl.AppendFormat(CultureInfo.InvariantCulture, format2, new object[2]
			{
				SPHttpUtility.UrlKeyValueEncode(strObject),
				SPHttpUtility.UrlKeyValueEncode(strListItemId)
			});
		}
	}

	internal static bool IsResourceThrottledPageRequest(HttpContext context)
	{
		if (context != null && context.Request != null)
		{
			return string.Equals(context.Request.FilePath, ResourceThrottledPageFilePath, StringComparison.OrdinalIgnoreCase);
		}
		return false;
	}

	internal static bool ShouldRedirectToResourceThrottledPage(HttpContext context)
	{
		if (context != null && context.Request != null && string.Equals(context.Request.HttpMethod, "GET", StringComparison.OrdinalIgnoreCase) && UseResourceThrottledPage)
		{
			bool flag = Microsoft.SharePoint.Client.Utility.IsClientQuery(context) || IsResponseEndDisallowed(context);
			bool flag2 = (IsBrowserRequest(context.Request) || IsMobileBrowserRequest(context.Request)) && !IsNonBrowserRequest(context.Request) && !flag;
			bool isSOAP = false;
			bool isWEC = false;
			IsSOAPOrWECRequest(out isSOAP, out isWEC);
			if (flag2 && !isSOAP)
			{
				return true;
			}
		}
		return false;
	}

	internal static void RedirectToResourceThrottledPage(HttpContext context)
	{
		StringBuilder stringBuilder = new StringBuilder(ResourceThrottledPageFilePath);
		SPLanguageCollection clientLanguages = GetClientLanguages(context);
		if (clientLanguages != null && clientLanguages.Count > 0)
		{
			SPLanguage sPLanguage = clientLanguages[0];
			ULS.SendTraceTag(6825485u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Verbose, "Resource Throttled page choosing language: '{0}' [{1}]", sPLanguage.LanguageTag, sPLanguage.LCID);
			stringBuilder.Append('#');
			stringBuilder.Append(sPLanguage.LCID.ToString(CultureInfo.InvariantCulture));
		}
		ULS.SendTraceTag(6825486u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "Redirecting to Resource Throttled response page '{0}'...", stringBuilder.ToString());
		Redirect(stringBuilder.ToString(), SPRedirectFlags.Static | SPRedirectFlags.DoNotEndResponse | SPRedirectFlags.DoNotEncodeUrl, context);
	}

	internal static SPListItem GetItemFromWopiUrl(Uri sharingObjURI, out bool isWopiUrl, SPWeb elevatedWeb = null)
	{
		SPListItem result = null;
		isWopiUrl = false;
		string absolutePath = sharingObjURI.AbsolutePath;
		if (absolutePath.EndsWith("WOPIFRAME.ASPX", StringComparison.OrdinalIgnoreCase) || absolutePath.EndsWith("WOPIFRAME2.ASPX", StringComparison.OrdinalIgnoreCase))
		{
			isWopiUrl = true;
			try
			{
				string query = sharingObjURI.Query;
				NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(query);
				SPWOPIHost.GetWopiTarget(HttpContext.Current, out var _, out var fileOrFolderObject, out var _, nameValueCollection["sourcedoc"], elevatedWeb);
				if (fileOrFolderObject is SPFile sPFile)
				{
					result = sPFile.Item;
				}
				else if (fileOrFolderObject is SPFolder sPFolder)
				{
					result = sPFolder.Item;
				}
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(4481438u, ULSCat.msoulscat_WSS_General, ex, "Exception while creating object from WOPI Url.");
				throw;
			}
		}
		return result;
	}

	private static void FindObjectAccessed(SPWeb web, SPSite site, out SPObjectType objType, out string strObject, out string strListItemId)
	{
		SPObjectType retObjType = SPObjectType.Web;
		string retStrObject = null;
		string retStrListItemId = null;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(site.ID);
			using SPWeb sPWeb = sPSite.OpenWeb(web.ID);
			try
			{
				Uri url = HttpContext.Current.Request.Url;
				bool isWopiUrl = false;
				SPListItem itemFromWopiUrl = GetItemFromWopiUrl(url, out isWopiUrl, sPWeb);
				if (isWopiUrl)
				{
					if (itemFromWopiUrl != null)
					{
						retObjType = SPObjectType.Item;
						retStrObject = itemFromWopiUrl.ParentList.ID.ToString();
						retStrListItemId = itemFromWopiUrl.ID.ToString(CultureInfo.InvariantCulture);
					}
					else
					{
						isWopiUrl = false;
						ULS.SendTraceTag(4481439u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Trying to parse wopiframe.aspx url to a document failed. We cannot display the correct AccessDenied page. {0}", url);
					}
				}
				else
				{
					Guid listId = Guid.Empty;
					object objectForUrl = sPWeb.GetObjectForUrl(url.AbsolutePath, out listId);
					if (objectForUrl is SPListItem sPListItem)
					{
						retObjType = SPObjectType.Item;
						retStrObject = listId.ToString();
						retStrListItemId = sPListItem.ID.ToString(CultureInfo.InvariantCulture);
					}
					else if (listId != Guid.Empty)
					{
						retObjType = SPObjectType.List;
						retStrObject = listId.ToString();
					}
				}
			}
			catch (ArgumentException)
			{
			}
			catch (DirectoryNotFoundException)
			{
			}
			catch (FileNotFoundException)
			{
			}
		});
		objType = retObjType;
		strObject = retStrObject;
		strListItemId = retStrListItemId;
	}

	private static bool matchLegacyFrontPageUa(string userAgent)
	{
		bool result = false;
		if (userAgent.StartsWith("Mozilla/4.0 (compatible; MS FrontPage ", StringComparison.OrdinalIgnoreCase))
		{
			string text = userAgent.Substring("Mozilla/4.0 (compatible; MS FrontPage ".Length).TrimStart(' ');
			int num = text.IndexOf('.');
			if (num > 0)
			{
				text = text.Substring(0, num);
				try
				{
					int num2 = short.Parse(text, CultureInfo.InvariantCulture);
					if (num2 <= 14)
					{
						result = true;
					}
				}
				catch (FormatException)
				{
				}
			}
		}
		return result;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static bool IsSearchRequest(HttpRequest request)
	{
		if (request != null)
		{
			return IsSearchRequest(request.UserAgent);
		}
		return false;
	}

	internal static bool IsSearchRequest(string userAgent)
	{
		bool result = false;
		if (!string.IsNullOrEmpty(userAgent))
		{
			int num = userAgent.IndexOf("MS Search", StringComparison.OrdinalIgnoreCase);
			if (num >= 0 && num < userAgent.IndexOf("Robot", StringComparison.OrdinalIgnoreCase))
			{
				result = true;
			}
		}
		return result;
	}

	internal static bool IsSearchCrawlerRequest(HttpRequest request)
	{
		bool flag = IsSearchRequest(request);
		if (!flag && request != null)
		{
			flag = request.Browser?.Crawler ?? false;
		}
		return flag;
	}

	internal static bool IsMangoRequest(HttpRequest request)
	{
		bool result = false;
		string userAgent = request.UserAgent;
		if (!string.IsNullOrEmpty(userAgent))
		{
			result = userAgent.IndexOf("Microsoft Office Mobile /14.0", StringComparison.OrdinalIgnoreCase) >= 0;
		}
		return result;
	}

	internal static bool IsForceWindowsOnlyRequest(HttpRequest request)
	{
		bool result = IsSearchRequest(request);
		if (request.Headers["X-FORMS_BASED_AUTH_ACCEPTED"] != null && request.Headers["X-FORMS_BASED_AUTH_ACCEPTED"].Equals("f", StringComparison.OrdinalIgnoreCase))
		{
			result = true;
		}
		return result;
	}

	internal static bool IsNonBrowserRequest(HttpRequest request)
	{
		if (request.Headers["X-FORMS_BASED_AUTH_ACCEPTED"] != null)
		{
			return request.Headers["X-FORMS_BASED_AUTH_ACCEPTED"].Equals("t", StringComparison.OrdinalIgnoreCase);
		}
		return false;
	}

	internal static bool IsBrowserRequest(HttpRequest request)
	{
		bool result = false;
		string userAgent = request.UserAgent;
		if (!string.IsNullOrEmpty(userAgent))
		{
			if (userAgent.StartsWith("Microsoft Data Access Internet Publishing Provider", StringComparison.OrdinalIgnoreCase) || userAgent.StartsWith("Microsoft-WebDAV-MiniRedir", StringComparison.OrdinalIgnoreCase))
			{
				result = false;
			}
			else if (userAgent.IndexOf("Mozilla", StringComparison.OrdinalIgnoreCase) >= 0 && userAgent.IndexOf("MSOffice 12", StringComparison.OrdinalIgnoreCase) < 0 && !matchLegacyFrontPageUa(userAgent) && userAgent.IndexOf("non-browser", StringComparison.OrdinalIgnoreCase) < 0)
			{
				result = true;
			}
		}
		else
		{
			result = false;
		}
		return result;
	}

	internal static bool IsMobileBrowserRequest(HttpRequest request)
	{
		if (request == null)
		{
			throw new ArgumentNullException("request");
		}
		if (!string.IsNullOrEmpty(request.UserAgent))
		{
			return request.Browser.IsMobileDevice;
		}
		return false;
	}

	internal static bool IsAuthenticatedWopiRequest()
	{
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthenticatedWopi) && SPGlobal.IsSPO)
		{
			if (SPThreadContext.Get("IsAuthenticatedWopiRequest") is string text)
			{
				return text == "true";
			}
			return false;
		}
		return false;
	}

	internal static bool IsResponseEndDisallowed(HttpContext context)
	{
		if (context != null && context.Items != null)
		{
			return context.Items["Microsoft.SharePoint.DisallowResponseEnd"] != null;
		}
		return false;
	}

	internal static void SetDisallowResponseEnd(HttpContext context, bool disallowResponseEnd)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (disallowResponseEnd)
		{
			context.Items["Microsoft.SharePoint.DisallowResponseEnd"] = true;
		}
		else
		{
			context.Items.Remove("Microsoft.SharePoint.DisallowResponseEnd");
		}
	}

	private static bool IfNecessarySend401(HttpContext context, SPIisSettings iisSettings, bool isSOAP, bool isBrowserRequest)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (iisSettings == null)
		{
			throw new ArgumentNullException("iisSettings");
		}
		bool result = false;
		bool flag = false;
		StringBuilder stringBuilder = new StringBuilder();
		ULSCat categoryID = ULSCat.msoulscat_WSS_ClaimsAuthentication;
		ULSTraceLevel level = ULSTraceLevel.Verbose;
		if (!iisSettings.UseClaimsAuthentication)
		{
			flag = true;
			stringBuilder.Append("Legacy Windows Authentication: Sending 401 ");
			categoryID = ULSCat.msoulscat_WSS_General;
		}
		else if (iisSettings.OnlyUseWindowsClaimsAuthenticationProvider)
		{
			flag = true;
			stringBuilder.Append("Claims Windows Sign-In: Sending 401 ");
		}
		else if (IsForceWindowsOnlyRequest(context.Request))
		{
			flag = true;
			stringBuilder.Append("Claims Windows Sign-In: Request forced to send 401 ");
		}
		else if (context.Request.ServerVariables["AUTH_FORCE_WINDOWS_MODE"] != null)
		{
			flag = true;
			stringBuilder.Append("Claims Windows Sign-In: Pipeline forced to send 401 ");
		}
		else
		{
			flag = false;
		}
		if (!flag)
		{
			flag = false;
		}
		else if (context.Items["ForcedSignout"] != null)
		{
			flag = true;
			stringBuilder.Append("for request '{0}' because the user being forced to reauthenticate.");
		}
		else if (!SPUtilityInternal.IsUserAuthenticated)
		{
			flag = true;
			stringBuilder.Append("for request '{0}' because the user is not authenticated and resource requires authentication.");
		}
		else if (!isBrowserRequest)
		{
			flag = true;
			stringBuilder.Append("for request '{0}' because the request is not from a browser.");
		}
		else if (isSOAP)
		{
			flag = true;
			stringBuilder.Append("for request '{0}' because the request is a SOAP request.");
		}
		else
		{
			flag = false;
		}
		if (!flag)
		{
			ULS.SendTraceTag(1431316u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.VerboseEx, "Not sending 401 for request '{0}' because the request or user doesn't need it.", SPAlternateUrl.ContextUri);
		}
		else
		{
			ULS.SendTraceTag(1431317u, categoryID, level, stringBuilder.ToString(), SPAlternateUrl.ContextUri);
			if (DeltaPage.IsStartPage && HttpContext.Current != null && HttpContext.Current.User != null && HttpContext.Current.User.Identity != null && !HttpContext.Current.User.Identity.IsAuthenticated)
			{
				ULS.SendTraceTag(1955164u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, string.Concat("401 UNAUTHORIZED on ", context.Request.Url, ": start.aspx is anonymously accessible but could not be shown to the user.  The most likely reason for this is that the master page contains a control which requires secure properties from an SPWeb (or other SharePoint object).  A control which requires this type of data must be inside an AjaxDelta."));
			}
			if (Microsoft.SharePoint.Client.Utility.IsClientQuery(context) || IsResponseEndDisallowed(context))
			{
				ULS.SendTraceTag(2883667u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "Throw UnauthorizedAccessException instead of SPUtilityInternal.Send401 for client.svc request.");
				throw CreateUnauthorizedAccessExceptionWithHttpStatusCode(HttpStatusCode.Unauthorized);
			}
			context.Response.Clear();
			context.Response.RedirectLocation = null;
			SPUtilityInternal.Send401(context);
			result = true;
		}
		return result;
	}

	private static string BuildMsoFbaHeaderReturnUrl()
	{
		string result = null;
		try
		{
			Uri uri = new Uri(SPAlternateUrl.ContextUri, "/");
			using SPSite site = new SPSite(uri.AbsoluteUri, SPUserToken.SystemAccount);
			if (!Uri.TryCreate("/" + GetLayoutsFolder(site) + "/error.aspx", UriKind.Relative, out var result2))
			{
				ULS.SendTraceTag(5804821u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Unexpected, "Couldn't build error url.");
			}
			else
			{
				result = new Uri(uri, result2).AbsoluteUri;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5804822u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "Exception building MSO-FBA return url header. Exception: '{0}'.", ex);
		}
		return result;
	}

	internal static bool HandleAccessDenied(HttpContext context)
	{
		bool flag = false;
		bool flag2 = false;
		using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
		{
			try
			{
				if (context == null)
				{
					throw new ArgumentNullException("context");
				}
				if (context.Request == null)
				{
					throw new UnauthorizedAccessException();
				}
				SPIisSettings settingsForContext = SPClaimProviderManager.GetSettingsForContext(SPAlternateUrl.ContextUri);
				if (settingsForContext == null)
				{
					ULS.SendTraceTag(1431318u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Could not load SPIisSettings for {0}.", SPAlternateUrl.ContextUri);
					return false;
				}
				flag2 = Microsoft.SharePoint.Client.Utility.IsClientQuery(context) || IsResponseEndDisallowed(context);
				bool flag3 = (IsBrowserRequest(context.Request) || IsMobileBrowserRequest(context.Request)) && !IsNonBrowserRequest(context.Request) && !flag2;
				bool flag4 = SPApplicationRequestHelper.IsOAuthRequest(context);
				bool isSOAP = false;
				bool isWEC = false;
				IsSOAPOrWECRequest(out isSOAP, out isWEC);
				context.Items["ResponseEnded"] = false;
				flag = IfNecessarySend401(context, settingsForContext, isSOAP, flag3);
				if (!flag && flag3 && !isSOAP)
				{
					if (SPUtilityInternal.IsUserAuthenticated)
					{
						string str = context.Request.RawUrl.ToUpperInvariant();
						if (SPUtilityInternal.StsContains(str, "AccessDenied.aspx"))
						{
							throw new UnauthorizedAccessException();
						}
						RedirectToAccessDeniedPage(context);
						flag = true;
					}
					else if (!settingsForContext.IsAnonymousOnly)
					{
						string text = context.Request.RawUrl.ToUpperInvariant();
						if (!SPUtilityInternal.StsContains(text, "Authenticate.aspx"))
						{
							if (IsCurrentRequestInitialMDSStartPage())
							{
								if (TryModifyCurrentResponseForUnauthorizedMDSRequest(context, SPAlternateUrl.ContextUri))
								{
									flag = true;
								}
								else
								{
									ULS.SendTraceTag(2429509u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "SPUtility.HandleAccessDenied: This is an MDS start page but MDS Handler failed to change response. [AlternateUrl:{0}] [RequestPath:{1}]", SPAlternateUrl.ContextUri.AbsoluteUri, text);
								}
							}
							else
							{
								ULS.SendTraceTag(2429510u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPUtility.HandleAccessDenied: This is not an MDS start page, continue with redirect to authenticate.aspx. [AlternateUrl:{0}] [RequestPath:{1}]", SPAlternateUrl.ContextUri.AbsoluteUri, text);
								string url = "Authenticate.aspx?Source=" + SPHttpUtility.UrlKeyValueEncode(context.Request.RawUrl);
								Redirect(url, SPRedirectFlags.RelativeToLayoutsPage, context);
								flag = true;
							}
						}
					}
					else
					{
						SPUtilityInternal.Send403(context);
					}
				}
				if (!flag && !flag3 && !flag4)
				{
					string components = context.Request.Url.GetComponents(UriComponents.PathAndQuery, UriFormat.UriEscaped);
					UriBuilder uriBuilder = new UriBuilder(SPAlternateUrl.ContextUri);
					Uri.TryCreate(FormsAuthentication.LoginUrl, UriKind.RelativeOrAbsolute, out var result);
					if (result.IsAbsoluteUri)
					{
						uriBuilder.Path = result.GetComponents(UriComponents.Path, UriFormat.UriEscaped);
					}
					else
					{
						uriBuilder.Path = Uri.UnescapeDataString(result.OriginalString);
					}
					if (!components.EndsWith("/", StringComparison.OrdinalIgnoreCase))
					{
						uriBuilder.Query = SPGlobal.strReturnUrl + "=/" + ContextLayoutsFolder + "/error.aspx&Source=" + HttpUtility.UrlEncode(components);
					}
					else
					{
						uriBuilder.Query = SPGlobal.strReturnUrl + "=/" + ContextLayoutsFolder + "/error.aspx";
					}
					if (context.Response.Headers["X-Forms_Based_Auth_Required"] == null)
					{
						string absoluteUri = uriBuilder.Uri.AbsoluteUri;
						context.Response.Headers.Add("X-Forms_Based_Auth_Required", absoluteUri);
					}
					if (context.Response.Headers["X-Forms_Based_Auth_Return_Url"] == null)
					{
						bool flag5 = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseFixedMsoFbaChallenge);
						if (flag5)
						{
							ULS.SendTraceTag(5804823u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "UseFixedMsoFbaChallenge is enabled.");
							string text2 = BuildMsoFbaHeaderReturnUrl();
							if (text2 != null)
							{
								context.Response.Headers.Add("X-Forms_Based_Auth_Return_Url", text2);
							}
							else
							{
								ULS.SendTraceTag(5804824u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "UseFixedMsoFbaChallenge is enabled but couldn't generate new header.");
								flag5 = false;
							}
						}
						if (!flag5)
						{
							ULS.SendTraceTag(5804825u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "Using legacy MSO-FBA header.");
							Uri.TryCreate("/" + ContextLayoutsFolder + "/error.aspx", UriKind.Relative, out var result2);
							string absoluteUri2 = new Uri(SPAlternateUrl.ContextUri, result2).AbsoluteUri;
							context.Response.Headers.Add("X-Forms_Based_Auth_Return_Url", absoluteUri2);
						}
					}
					if (!flag2)
					{
						context.Response.Headers.Remove("Content-Length");
						context.Response.Headers.Add("Content-Length", "0");
					}
					if (context.Response.Headers["X-MSDAVEXT_Error"] == null)
					{
						string text3 = "917656; ";
						string str2 = SPResource.GetString("FormsAuthenticationNotBrowser");
						text3 += HttpUtility.UrlEncode(str2);
						context.Response.Headers.Add("X-MSDAVEXT_Error", text3);
					}
					context.Response.RedirectLocation = string.Empty;
					if (flag2)
					{
						ULS.SendTraceTag(2883668u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "Throw UnauthorizedAccessException instead of SPUtilityInternal.Send403 for client.svc request.");
						throw CreateUnauthorizedAccessExceptionWithHttpStatusCode(HttpStatusCode.Forbidden);
					}
					SPUtilityInternal.Send403(context);
					flag = true;
				}
			}
			catch (UnauthorizedAccessException)
			{
				throw;
			}
		}
		return flag;
	}

	private static UnauthorizedAccessException CreateUnauthorizedAccessExceptionWithHttpStatusCode(HttpStatusCode statusCode)
	{
		string message = SPResource.GetString(CultureInfo.CurrentUICulture, "AccessDenied");
		ClientServiceException ex = new ClientServiceException(message);
		ex.ErrorInformation = new ErrorInformation();
		ex.ErrorInformation.ErrorCode = -2147024891;
		ex.ErrorInformation.HttpStatusCode = statusCode;
		return new UnauthorizedAccessException(message, ex);
	}

	/// <param name="ex"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void HandleAccessDenied(Exception ex)
	{
		HttpContext current = HttpContext.Current;
		if (current == null || Microsoft.SharePoint.Client.Utility.IsClientQuery(current) || IsResponseEndDisallowed(current))
		{
			ULS.SendTraceTag(2883669u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Access Denied. There is no HTTP context or it's CSOM calls. Rethrow exception: {0}", ex.ToString());
			throw ex;
		}
		if (current.Handler is Page page)
		{
			ScriptManager current2 = ScriptManager.GetCurrent(page);
			if (current2 != null && current2.IsInAsyncPostBack)
			{
				throw ex;
			}
		}
		if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium))
		{
			string text = ex.StackTrace;
			if (string.IsNullOrEmpty(text))
			{
				text = StackTraceString(1);
			}
			ULS.SendTraceTag(1718903856u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Access Denied. Exception: {0}, StackTrace:{1}.", ex.Message, text);
		}
		HandleAccessDenied(current);
		throw ex;
	}

	internal static ErrorInformation GetErrorInformationForUnauthorizedAccessException(UnauthorizedAccessException unauthEx)
	{
		if (unauthEx == null)
		{
			throw new ArgumentNullException("unauthEx");
		}
		HttpContext current = HttpContext.Current;
		if (HttpContext.Current == null || HttpContext.Current.Request == null)
		{
			return null;
		}
		if (unauthEx.InnerException is ClientServiceException ex)
		{
			return ex.ErrorInformation;
		}
		try
		{
			HandleAccessDenied(current);
		}
		catch (UnauthorizedAccessException ex2)
		{
			if (ex2.InnerException is ClientServiceException ex3)
			{
				return ex3.ErrorInformation;
			}
		}
		return null;
	}

	internal static string EnsureUrlSkipsFormsAuthModuleRedirection(string url, bool urlIsQueryStringOnly)
	{
		if (!url.Contains(SPGlobal.strReturnUrl + "="))
		{
			url = ((!urlIsQueryStringOnly) ? (url + ((url.IndexOf('?') == -1) ? "?" : "&")) : (url + (string.IsNullOrEmpty(url) ? "" : "&")));
			url = url + SPGlobal.strReturnUrl + "=";
		}
		return url;
	}

	internal static void HandleLoginAsAnotherUser(bool redirectOnSuccess)
	{
		HttpContext current = HttpContext.Current;
		if (current == null)
		{
			throw new InvalidOperationException();
		}
		string name = current.User.Identity.Name;
		if (current.Session != null)
		{
			current.Session.Clear();
		}
		string text = Encoding.ASCII.GetString(Encoding.UTF7.GetBytes(name));
		HttpRequest request = current.Request;
		HttpCookie httpCookie = request.Cookies["previousLoggedInAs"];
		if (httpCookie == null || string.IsNullOrEmpty(httpCookie.Value))
		{
			httpCookie = new HttpCookie("previousLoggedInAs", text);
			if (current.Request.IsSecureConnection)
			{
				httpCookie.Secure = true;
			}
			current.Response.Cookies.Add(httpCookie);
		}
		SPIisSettings settingsForContext = SPClaimProviderManager.GetSettingsForContext(SPAlternateUrl.GetOriginalUriFromRequest(request));
		bool flag = settingsForContext.UseWindowsClaimsAuthenticationProvider && settingsForContext.ClaimsAuthenticationProviders.Count() == 1;
		int num = ((flag || SPSecurity.AuthenticationMode == AuthenticationMode.Windows) ? 4 : 2);
		int num2 = 0;
		HttpCookie httpCookie2 = current.Request.Cookies["loginAsDifferentAttemptCount"];
		if (httpCookie2 == null || string.IsNullOrEmpty(httpCookie2.Value))
		{
			httpCookie2 = new HttpCookie("loginAsDifferentAttemptCount");
			if (current.Request.IsSecureConnection)
			{
				httpCookie2.Secure = true;
			}
		}
		else
		{
			num2 = int.Parse(httpCookie2.Value, CultureInfo.InvariantCulture);
		}
		num2 = (num2 + 1) % num;
		if (num2 != 0 && httpCookie.Value == text)
		{
			bool flag2 = IsBrowserRequest(request);
			if (!flag2 && AuthenticationMode.Windows == SPSecurity.AuthenticationMode)
			{
				flag2 = true;
			}
			if (!flag2 && flag)
			{
				ULS.SendTraceTag(1431319u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Claims Windows Sign-In: Sending 401 since user is signing-in as a different user for request '{0}'.", SPAlternateUrl.ContextUri);
				flag2 = true;
			}
			if (flag2)
			{
				httpCookie2.Value = num2.ToString(CultureInfo.InvariantCulture);
				current.Response.Cookies.Add(httpCookie2);
				current.Response.AppendHeader("Connection", "close");
				SendAccessDeniedHeader(new UnauthorizedAccessException());
			}
			else
			{
				SPUtilityInternal.Send403(current);
			}
		}
		else
		{
			httpCookie2.Value = string.Empty;
			current.Response.Cookies.Add(httpCookie2);
			httpCookie.Value = string.Empty;
			current.Response.Cookies.Add(httpCookie);
			if (redirectOnSuccess)
			{
				Redirect(SPControl.GetContextWeb(current).Url, SPRedirectFlags.UseSource, current);
			}
		}
	}

	internal static void MarkCookieAsShareable(HttpCookie cookie, bool isShareable)
	{
		if (UseCookieWorkaround)
		{
			ShareablePropertyInfo.SetValue(cookie, isShareable, null);
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void EnsureAuthentication()
	{
		SPWeb web = null;
		if (HttpContext.Current != null)
		{
			web = (SPWeb)HttpContext.Current.Items["HttpHandlerSPWeb"];
		}
		EnsureAuthentication(web);
	}

	/// <summary>Determines whether the current user is an authenticated user of the specified site and, if not, requests a user name and password, and then opens the Error page for an access denied exception so that the user must request access to the site or list from the owner.</summary>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void EnsureAuthentication(SPWeb web)
	{
		if (web == null || !SPUtilityInternal.IsUserAuthenticated)
		{
			SendAccessDeniedHeader(new UnauthorizedAccessException());
		}
	}

	/// <summary>Determines whether the current user is a site administrator on the specified site and, if not, requests a user name and password, and then opens the Error page for an access denied exception so that the user must request access to the site or list from the owner.</summary>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void EnsureSiteAdminAccess(SPWeb web)
	{
		EnsureAuthentication(web);
		if (!web.UserIsSiteAdmin)
		{
			HandleAccessDenied(new UnauthorizedAccessException());
		}
	}

	internal static bool IsLockedRoleDefinition(SPRoleDefinition sproleT)
	{
		if (sproleT.Type != SPRoleType.Administrator)
		{
			return sproleT.Type == SPRoleType.Guest;
		}
		return true;
	}

	internal static bool IsNonDeletableRoleDefinition(SPRoleDefinition sproleT)
	{
		if (SPFarm.CheckFlag(ServerDebugFlags.DisableNoDeleteBuiltinRoles))
		{
			return IsLockedRoleDefinition(sproleT);
		}
		if (sproleT.Type != SPRoleType.Administrator && sproleT.Type != SPRoleType.WebDesigner && sproleT.Type != SPRoleType.Editor && sproleT.Type != SPRoleType.Contributor && sproleT.Type != SPRoleType.Reader)
		{
			return sproleT.Type == SPRoleType.Guest;
		}
		return true;
	}

	internal static void IsSOAPOrWECRequest(out bool isSOAP, out bool isWEC)
	{
		HttpContext current = HttpContext.Current;
		isSOAP = false;
		isWEC = false;
		if (current == null || current.Request == null || current.Request.Headers == null)
		{
			return;
		}
		NameValueCollection headers = current.Request.Headers;
		string[] allKeys = headers.AllKeys;
		foreach (string text in allKeys)
		{
			if (text == null)
			{
				continue;
			}
			switch (text.ToLowerInvariant())
			{
			case "soapaction":
				isSOAP = true;
				return;
			case "content-type":
			{
				string text2 = headers[text];
				if (text2 != null && text2.Trim().StartsWith("application/soap+xml", StringComparison.InvariantCultureIgnoreCase))
				{
					isSOAP = true;
					return;
				}
				break;
			}
			case "x-vermeer-content-type":
				isWEC = true;
				return;
			}
		}
	}

	internal static SPListItemCollection GetUniqueItems(SPList list, int numberOfItemsToFetch)
	{
		Collection<SPListItemInfo> itemsWithUniquePermissionsInternal = list.GetItemsWithUniquePermissionsInternal(numberOfItemsToFetch, folderOnly: false);
		if (itemsWithUniquePermissionsInternal.Count == 0)
		{
			return null;
		}
		SPQuery sPQuery = new SPQuery();
		StringBuilder stringBuilder = new StringBuilder("<View Scope=\"RecursiveAll\" ModerationType=\"Moderator\"><Query><Where><In><FieldRef Name=\"ID\" /><Values>");
		foreach (SPListItemInfo item in itemsWithUniquePermissionsInternal)
		{
			stringBuilder = stringBuilder.Append("<Value Type=\"Integer\">" + item.Id + "</Value>");
		}
		stringBuilder = stringBuilder.Append("</Values></In></Where><OrderBy><FieldRef Name=\"Title\" /></OrderBy></Query><ViewFields><FieldRef Name=\"FSObjType\" /><FieldRef Name=\"Title\" /><FieldRef Name=\"ID\" /><FieldRef Name=\"FileLeafRef\" /><FieldRef Name=\"ProgId\" /></ViewFields></View>");
		sPQuery.ViewXml = stringBuilder.ToString();
		return list.GetItems(sPQuery);
	}

	/// <param name="urlProposed"></param>
	/// <param name="flags"></param>
	/// <param name="context"></param>
	/// <param name="queryString"></param>
	/// <param name="urlRedirect"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static bool DetermineRedirectUrl(string urlProposed, SPRedirectFlags flags, HttpContext context, string queryString, out string urlRedirect)
	{
		return DetermineRedirectUrl(urlProposed, flags, context, null, queryString, out urlRedirect);
	}

	internal static bool DetermineRedirectUrl(string urlProposed, SPRedirectFlags flags, HttpContext context, SPWeb overrideWeb, string queryString, out string urlRedirect)
	{
		string text = null;
		bool flag = false;
		bool isTrusted = SPRedirectFlags.Trusted == (flags & SPRedirectFlags.Trusted);
		if (SPRedirectFlags.UseSource == (flags & SPRedirectFlags.UseSource))
		{
			string value = SPRequestParameterUtility.GetValue<string>(context.Request, "Source");
			if (string.IsNullOrEmpty(value))
			{
				value = SPRequestParameterUtility.GetValue<string>(context.Request, "NextUsing");
			}
			if (string.IsNullOrEmpty(value))
			{
				value = SPRequestParameterUtility.GetValue<string>(context.Request, "NextPage");
			}
			if (!string.IsNullOrEmpty(value))
			{
				text = SPHttpUtility.UrlPathDecode(value, allowHashParameter: true);
				if (SPRedirectFlags.AllowWebRelativeSource == (flags & SPRedirectFlags.AllowWebRelativeSource) && SPRequestParameterUtility.GetValue<string>(context.Request, "WebRelativeSource") == "1")
				{
					SPWeb sPWeb = overrideWeb;
					if (sPWeb == null)
					{
						ULS.SendTraceTag(4834314u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Verbose, "overrideWeb is null, using context web.");
						sPWeb = SPControl.GetContextWeb(context);
					}
					if (sPWeb == null)
					{
						ULS.SendTraceTag(4834315u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.High, "There is no context web");
						throw new InvalidOperationException();
					}
					text = SPUrlUtility.CombineUrl(sPWeb.ServerRelativeUrl, text);
				}
				flag = RedirectValidateInternal(text, overrideWeb, context, isTrusted);
			}
		}
		if (!flag)
		{
			string redirectUrlFromCustomRedirectHandler = SPCustomRedirect.GetRedirectUrlFromCustomRedirectHandler(context.Request);
			if (!string.IsNullOrEmpty(redirectUrlFromCustomRedirectHandler))
			{
				text = redirectUrlFromCustomRedirectHandler;
				flag = true;
			}
		}
		if (!flag)
		{
			text = urlProposed;
			if (SPRedirectFlags.Static == (flags & SPRedirectFlags.Static))
			{
				if (!string.IsNullOrEmpty(text))
				{
					flag = true;
				}
				if (flag && SPRedirectFlags.RelativeToLayoutsPage == (flags & SPRedirectFlags.RelativeToLayoutsPage))
				{
					bool includeLCID = SPRedirectFlags.RelativeToLocalizedLayoutsPage == (flags & SPRedirectFlags.RelativeToLocalizedLayoutsPage);
					bool doNotInitWeb = SPRedirectFlags.DoNotInitWeb == (flags & SPRedirectFlags.DoNotInitWeb);
					string fullOrRelativeUrl = "layouts/" + urlProposed;
					fullOrRelativeUrl = Microsoft.SharePoint.WebPartPages.Utility.CanonicalizeFullOrRelativeUrl(fullOrRelativeUrl, includeQueryString: true);
					if (!fullOrRelativeUrl.StartsWith("layouts/", StringComparison.OrdinalIgnoreCase))
					{
						ULS.SendTraceTag(1714893176u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "refuse to redirect to [{0}] with the RelativeToLayoutsPage", urlProposed);
						flag = false;
					}
					else
					{
						text = DetermineLayoutsUrl(overrideWeb, context, includeLCID, doNotInitWeb);
						text += urlProposed;
					}
				}
			}
			else
			{
				flag = RedirectValidateInternal(text, overrideWeb, context, isTrusted);
			}
		}
		if (flag)
		{
			if (!string.IsNullOrEmpty(queryString))
			{
				text = ((text.IndexOf('?') != -1) ? (text + "&") : (text + "?"));
				text += queryString;
			}
			else if (SPRedirectFlags.RetainUrlHash != (flags & SPRedirectFlags.RetainUrlHash) && !string.IsNullOrEmpty(text))
			{
				int num = text.IndexOf('?');
				if (num > 0)
				{
					num = text.IndexOf('#');
					if (num > 0)
					{
						text = text.Substring(0, num);
					}
				}
			}
			if (SPRedirectFlags.DoNotEncodeUrl != (flags & SPRedirectFlags.DoNotEncodeUrl))
			{
				text = SPHttpUtility.UrlPathEncode(text, allowHashParameter: true, encodeUnicodeCharacters: true, rfcCompliant: true);
			}
			if (context != null && SPRequestParameterUtility.HasParameter(context.Request, "IsDlg"))
			{
				text = AppendDialogToUrl(text);
			}
			urlRedirect = text;
		}
		else
		{
			urlRedirect = null;
		}
		string text2 = null;
		if (SPRedirectFlags.ForceNonMDSRedirect != (flags & SPRedirectFlags.ForceNonMDSRedirect))
		{
			text2 = DeltaPage.DetermineRedirectUrl(context, urlRedirect);
		}
		if (!string.IsNullOrEmpty(text2))
		{
			urlRedirect = text2;
		}
		return flag;
	}

	internal static string DetermineLayoutsUrl(SPWeb overrideWeb, HttpContext context, bool includeLCID, bool doNotInitWeb)
	{
		string empty = string.Empty;
		SPWeb sPWeb = null;
		if (overrideWeb != null)
		{
			sPWeb = ((overrideWeb.PublicPropertiesInited || !doNotInitWeb) ? overrideWeb : null);
		}
		else if (doNotInitWeb)
		{
			sPWeb = (SPWeb)context.Items["HttpHandlerSPWeb"];
			if (sPWeb == null || !sPWeb.PublicPropertiesInited)
			{
				sPWeb = null;
			}
		}
		else
		{
			sPWeb = SPControl.GetContextWeb(context);
		}
		if (sPWeb == null)
		{
			empty = LAYOUTS_LATESTVERSION;
			if (includeLCID)
			{
				empty = empty + SPGlobal.ServerCulture.LCID + "/";
			}
		}
		else
		{
			try
			{
				empty = GetWebLayoutsFolder(sPWeb);
				if (includeLCID)
				{
					empty = empty + sPWeb.Language + "/";
				}
			}
			catch (Exception)
			{
				try
				{
					empty = sPWeb.Site.Url + "/" + GetLayoutsFolder(sPWeb.Site) + "/";
				}
				catch (Exception)
				{
					empty = LAYOUTS_LATESTVERSION;
				}
				if (includeLCID)
				{
					empty = empty + SPGlobal.ServerCulture.LCID + "/";
				}
			}
		}
		return empty;
	}

	/// <param name="url"></param>
	/// <param name="flags"></param>
	/// <param name="context"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static bool Redirect(string url, SPRedirectFlags flags, HttpContext context)
	{
		return Redirect(url, flags, context, null);
	}

	/// <param name="url"></param>
	/// <param name="flags"></param>
	/// <param name="context"></param>
	/// <param name="queryString"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static bool Redirect(string url, SPRedirectFlags flags, HttpContext context, string queryString)
	{
		string urlRedirect = null;
		bool flag = DetermineRedirectUrl(url, flags, context, queryString, out urlRedirect);
		if (flag)
		{
			bool flag2 = SPRedirectFlags.DoNotEndResponse == (flags & SPRedirectFlags.DoNotEndResponse);
			bool flag3 = DeltaPage.IsDeltaRedirectDisabled(context);
			if (!flag3 && DeltaPage.IsRenderingDelta(context))
			{
				if (context.Handler is DeltaPage deltaPage)
				{
					deltaPage.Redirect(context, urlRedirect, !flag2);
				}
			}
			else
			{
				bool flag4 = !flag3 && IsMDSEnabled(context) && !IsDialogUrl(urlRedirect) && IsBrowserRequest(context.Request) && SPRedirectFlags.AttemptMDSNavigate == (flags & SPRedirectFlags.AttemptMDSNavigate) && !Microsoft.SharePoint.Client.Utility.IsClientQuery(context);
				bool flag5 = false;
				if (flag4)
				{
					flag5 = DeltaPage.AttemptMDSRedirect(context, urlRedirect, !flag2);
				}
				if (!flag4 || !flag5)
				{
					SPLongOperation currentLongOperation = SPLongOperation.CurrentLongOperation;
					if (currentLongOperation != null)
					{
						currentLongOperation.End(url, flags, context, queryString);
					}
					else
					{
						if (Microsoft.SharePoint.Client.Utility.IsClientQuery(context))
						{
							RedirectException ex = new RedirectException(urlRedirect);
							context.Items[typeof(RedirectException)] = ex;
							throw ex;
						}
						try
						{
							context.Response.Redirect(urlRedirect, !flag2);
						}
						catch (Exception ex2)
						{
							if (ex2 is ThreadAbortException && !flag2)
							{
								throw;
							}
							ULS.SendTraceTag(1650537329u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "Redirect to {0} failed. Exception: {1}", url, ex2.ToString());
						}
					}
				}
			}
		}
		return flag;
	}

	/// <param name="url"></param>
	/// <param name="context"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool RedirectValidate(string url, HttpContext context)
	{
		return RedirectValidateInternal(url, null, context, isTrusted: false);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool RedirectValidate(string url, SPWeb web)
	{
		return RedirectValidateInternal(url, web, null, isTrusted: false);
	}

	private static bool RedirectValidateInternal(string url, SPWeb web, HttpContext context, bool isTrusted)
	{
		bool result = false;
		if (!string.IsNullOrEmpty(url))
		{
			if (SPUrlUtility.IsUrlRelative(url))
			{
				int num = url.IndexOf("?");
				if (num > 0)
				{
					url = url.Substring(0, num);
				}
				string text = SPHttpUtility.UrlPathDecode(url, allowHashParameter: false);
				int num2 = text.IndexOf("?");
				if (num2 > 0)
				{
					text = text.Substring(0, num2);
				}
				if (SPUtilityInternal.IndexOfIllegalCharInUrlPath(text) < 0)
				{
					result = true;
				}
			}
			else if (url.StartsWith("http://") || url.StartsWith("https://"))
			{
				if (!isTrusted)
				{
					if (web == null)
					{
						web = SPControl.GetContextWeb(context);
					}
					if (web != null)
					{
						result = web.Request.IsUrlSafeForRedirect(url);
					}
				}
				else
				{
					result = true;
				}
			}
		}
		return result;
	}

	private static string GetCallStackForRedirect(HttpContext context)
	{
		int num = 0;
		string text = "";
		if (context != null)
		{
			text = context.Items["SLAPIErrorCallStack"] as string;
		}
		if (string.IsNullOrEmpty(text))
		{
			StackTrace stackTrace = new StackTrace();
			StackFrame frame = stackTrace.GetFrame(1);
			string name = frame.GetMethod().Name;
			text = stackTrace.ToString();
			num = text.LastIndexOf(name, StringComparison.OrdinalIgnoreCase);
			num = text.IndexOf(" at", num, StringComparison.OrdinalIgnoreCase);
			if (num < 0)
			{
				return "";
			}
			text = text.Substring(num);
			if (context != null)
			{
				context.Items["SLAPIErrorCallStack"] = text;
			}
		}
		return text;
	}

	internal static void InitializeErrorsLogging(string callStack, string displayDetails, string displayDescription)
	{
		string pPUID = null;
		string pDisplayTitle = null;
		string pCallingFunction = null;
		string pUrl = null;
		string pUserAgent = null;
		bool pIsIncidentTriggered = false;
		HttpContext current = HttpContext.Current;
		if (current != null)
		{
			if (string.IsNullOrEmpty(callStack))
			{
				callStack = current.Items["SLAPIErrorCallStack"] as string;
			}
			if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.GetFunctionNameFromCallStack))
			{
				if (string.IsNullOrEmpty(callStack))
				{
					return;
				}
				pCallingFunction = GetFunctionNameFromCallStackFlightOn(callStack);
			}
			else
			{
				pCallingFunction = GetFunctionNameFromCallStackFlightOff(callStack);
			}
			if (current.Request != null)
			{
				Uri url = current.Request.Url;
				if (url != null)
				{
					pUrl = url.ToString();
				}
				pUserAgent = current.Request.UserAgent;
			}
			if (string.IsNullOrEmpty(displayDetails))
			{
				displayDetails = current.Items["ErrorText"] as string;
			}
			if (string.IsNullOrEmpty(displayDescription))
			{
				displayDescription = current.Items["Title"] as string;
			}
		}
		if (SPGlobal.IsSPO)
		{
			pIsIncidentTriggered = SPOIncidentsDetectionJob.GetSPOIncidentBitStatus();
		}
		ErrorAspxLogging usageEvent = new ErrorAspxLogging(pPUID, pUrl, pCallingFunction, callStack, pDisplayTitle, displayDescription, displayDetails, pUserAgent, pIsIncidentTriggered);
		SPSimpleUsageEventLog.WriteLog(usageEvent);
	}

	internal static void RedirectToErrorPage(string message, string linkText, string linkUrl, HttpContext context)
	{
		string strUrl = "error.aspx";
		string callStackForRedirect = GetCallStackForRedirect(null);
		if (!string.IsNullOrEmpty(message))
		{
			strUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(strUrl, "ErrorText", message);
		}
		if (!string.IsNullOrEmpty(linkText))
		{
			strUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(strUrl, "ErrorLinkTextID", linkText);
		}
		if (!string.IsNullOrEmpty(linkUrl))
		{
			strUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(strUrl, "ErrorLinkNavigateUrl", linkUrl);
		}
		strUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(strUrl, "ErrorCorrelationId", ULS.CorrelationGet().ToString());
		InitializeErrorsLogging(callStackForRedirect, message, linkText);
		Redirect(strUrl, SPRedirectFlags.RelativeToLayoutsPage, context);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void RedirectToErrorPage(string title, string message, string linkText, Uri linkUri, bool isDetailsShown, HttpContext context)
	{
		string strUrl = "error.aspx";
		string callStackForRedirect = GetCallStackForRedirect(null);
		if (!string.IsNullOrEmpty(message))
		{
			strUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(strUrl, "ErrorText", message);
		}
		if (!string.IsNullOrEmpty(linkText))
		{
			strUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(strUrl, "ErrorLinkTextID", linkText);
		}
		if (linkUri != null)
		{
			strUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(strUrl, "ErrorLinkNavigateUrl", linkUri.AbsoluteUri);
		}
		if (!string.IsNullOrEmpty(title))
		{
			strUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(strUrl, "Title", title);
		}
		strUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(strUrl, "IsDetailsShown", isDetailsShown.ToString(CultureInfo.InvariantCulture));
		strUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(strUrl, "ErrorCorrelationId", ULS.CorrelationGet().ToString());
		InitializeErrorsLogging(callStackForRedirect, message, linkText);
		Redirect(strUrl, SPRedirectFlags.RelativeToLayoutsPage, context);
	}

	internal static void RedirectToSuccessPage(string message, string messageParam, string nextUrl, string linkText, string linkUrl, bool showIcon, HttpContext context)
	{
		string text = "success.aspx";
		if (!string.IsNullOrEmpty(message))
		{
			text = SPUtilityInternal.AppendQueryStringParameterToUrl(text, "SuccessText", message);
		}
		if (!string.IsNullOrEmpty(messageParam))
		{
			text = SPUtilityInternal.AppendQueryStringParameterToUrl(text, "SuccessPrm", messageParam);
		}
		if (!string.IsNullOrEmpty(nextUrl))
		{
			text = SPUtilityInternal.AppendQueryStringParameterToUrl(text, "NextUrl", nextUrl);
		}
		if (!string.IsNullOrEmpty(linkText))
		{
			text = SPUtilityInternal.AppendQueryStringParameterToUrl(text, "LinkText", linkText);
		}
		if (!string.IsNullOrEmpty(linkUrl))
		{
			text = SPUtilityInternal.AppendQueryStringParameterToUrl(text, "LinkUrl", linkUrl);
		}
		if (showIcon)
		{
			text = SPUtilityInternal.AppendQueryStringParameterToUrl(text, "icon", "1");
		}
		Redirect(text, SPRedirectFlags.RelativeToLayoutsPage, context);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal static void TransferToErrorPageInternal(string message, string linkText, string linkUrl, int statusCode)
	{
		HttpContext current = HttpContext.Current;
		if (current == null)
		{
			return;
		}
		GetCallStackForRedirect(current);
		object obj = current.Items["ResponseEnded"];
		if (obj != null && (bool)obj)
		{
			return;
		}
		current.Server.ClearError();
		bool shouldIgnoreLinkValidation = false;
		SPOIncidentsDetectionJob.UpdateErrorTextsIfNeeded(ref message, ref linkText, ref linkUrl, ref shouldIgnoreLinkValidation);
		SPLongOperation currentLongOperation = SPLongOperation.CurrentLongOperation;
		if (currentLongOperation != null)
		{
			RedirectToErrorPage(message, linkText, linkUrl, current);
			return;
		}
		if (message != null)
		{
			current.Items["ErrorText"] = message;
		}
		if (linkText != null)
		{
			current.Items["ErrorLinkTextID"] = linkText;
		}
		if (linkUrl != null)
		{
			current.Items["ErrorLinkNavigateUrl"] = linkUrl;
		}
		current.Items["ErrorCorrelationId"] = ULS.CorrelationGet().ToString();
		current.Items["IgnoreRedirectValidation"] = shouldIgnoreLinkValidation.ToString();
		try
		{
			current.Response.Clear();
			if (statusCode != 200)
			{
				current.Response.StatusCode = statusCode;
			}
			current.Server.Transfer("~/" + ContextLayoutsFolder + "/error.aspx");
		}
		catch (ThreadAbortException)
		{
			throw;
		}
		catch
		{
			Redirect("error.aspx", SPRedirectFlags.RelativeToLayoutsPage, current);
		}
	}

	/// <param name="message"></param>
	/// <param name="linkText"></param>
	/// <param name="linkUrl"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void TransferToErrorPage(string message, string linkText, string linkUrl)
	{
		TransferToErrorPageInternal(message, linkText, linkUrl, 200);
	}

	/// <param name="message"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void TransferToErrorPage(string message)
	{
		TransferToErrorPageInternal(message, null, null, 200);
	}

	/// <param name="message"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void TransferToSuccessPage(string message)
	{
		TransferToSuccessPage(message, null, null, null);
	}

	/// <param name="message"></param>
	/// <param name="nextUrl"></param>
	/// <param name="linkText"></param>
	/// <param name="linkUrl"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void TransferToSuccessPage(string message, string nextUrl, string linkText, string linkUrl)
	{
		TransferToSuccessPage(message, null, nextUrl, linkText, linkUrl, showIcon: false);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void TransferToSuccessPage(string message, string messageParam, string nextUrl, string linkText, string linkUrl, bool showIcon)
	{
		HttpContext current = HttpContext.Current;
		if (current == null)
		{
			return;
		}
		object obj = current.Items["ResponseEnded"];
		if (obj != null && (bool)obj)
		{
			return;
		}
		SPLongOperation currentLongOperation = SPLongOperation.CurrentLongOperation;
		if (currentLongOperation != null)
		{
			RedirectToSuccessPage(message, messageParam, nextUrl, linkText, linkUrl, showIcon, current);
			return;
		}
		current.Items["SuccessText"] = message;
		if (!string.IsNullOrEmpty(nextUrl))
		{
			current.Items["NextUrl"] = nextUrl;
		}
		if (!string.IsNullOrEmpty(linkUrl))
		{
			current.Items["LinkUrl"] = linkUrl;
		}
		if (!string.IsNullOrEmpty(linkText))
		{
			current.Items["LinkText"] = linkText;
		}
		try
		{
			current.Response.Clear();
			current.Server.Transfer("~/" + ContextLayoutsFolder + "/success.aspx");
		}
		catch (Exception ex)
		{
			if (!(ex is ThreadAbortException))
			{
				Redirect("success.aspx", SPRedirectFlags.RelativeToLayoutsPage, current);
			}
		}
	}

	internal static string GetRedirectUrl(HttpRequest request, SPList list)
	{
		string text = SPRequestParameterUtility.GetValue<string>(request, "Source");
		if (!SPUrlUtility.IsProtocolAllowed(text))
		{
			text = string.Empty;
		}
		if (!string.IsNullOrEmpty(text))
		{
			text = SPHttpUtility.UrlPathDecode(text, allowHashParameter: true);
			if (!RedirectValidate(text, HttpContext.Current))
			{
				text = null;
			}
		}
		if (string.IsNullOrEmpty(text))
		{
			text = SPCustomRedirect.GetRedirectUrlFromCustomRedirectHandler(request);
		}
		if (string.IsNullOrEmpty(text) && list != null)
		{
			SPWeb web = list.Lists.Web;
			text = ((!(list.ID == web.UserInfoListId)) ? list.RootFolderUrl : (GetLayoutsFolder(web) + "/people.aspx"));
			text = web.GetServerRelativeUrlFromUrl(text, includeQueryString: true, canonicalizeUrl: false);
		}
		return text;
	}

	internal static string GetFormParameter(string key)
	{
		return HttpContext.Current.Request.Params[key];
	}

	internal static string GetSourcePageUrl()
	{
		string sourceName;
		return GetSourcePageUrl(out sourceName);
	}

	internal static string GetSourcePageUrl(out string sourceName)
	{
		string text = GetRedirectUrl(HttpContext.Current.Request, null);
		sourceName = GetFormParameter("sname");
		bool flag = string.IsNullOrEmpty(text);
		if (flag)
		{
			text = SPContext.Current.Web.ServerRelativeUrl;
		}
		if (string.IsNullOrEmpty(sourceName) || flag)
		{
			sourceName = SPContext.Current.Web.Title;
		}
		return text;
	}

	internal static string GetErrorMessageFromException(Exception e, bool renderForEdit, out Exception exceptionUsedForMessage)
	{
		return GetErrorMessageFromException(e, renderForEdit, null, out exceptionUsedForMessage);
	}

	internal static string GetErrorMessageFromException(Exception e, bool renderForEdit, string genericErrorText, out Exception exceptionUsedForMessage)
	{
		string text = null;
		exceptionUsedForMessage = null;
		if (e != null)
		{
			ULS.SendTraceTag(2405978u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Getting Error Message for Exception {0}", e.ToString());
			WebPartPageUserException ex = null;
			SPException ex2 = null;
			HttpParseException ex3 = null;
			SPUpgradeException ex4 = null;
			ViewStateException ex5 = null;
			Exception ex6 = null;
			TypeLoadException ex7 = null;
			for (Exception ex8 = e; ex8 != null; ex8 = ex8.InnerException)
			{
				if (ex8 is WebPartPageUserException)
				{
					ex = ex8 as WebPartPageUserException;
				}
				else if (ex8 is SPException)
				{
					ex2 = ex8 as SPException;
				}
				else if (ex8 is HttpParseException)
				{
					ex3 = ex8 as HttpParseException;
				}
				else if (ex8 is SPUpgradeException)
				{
					ex4 = ex8 as SPUpgradeException;
				}
				else if (ex8 is ViewStateException)
				{
					ex5 = ex8 as ViewStateException;
				}
				else if (ex8 is TypeLoadException)
				{
					ex7 = ex8 as TypeLoadException;
				}
				ex6 = ex8;
			}
			if (ex != null)
			{
				exceptionUsedForMessage = ex;
				text = ex.Message;
			}
			else if (ex4 != null)
			{
				exceptionUsedForMessage = ex4;
				text = ex4.Message;
			}
			else if (ex2 != null)
			{
				exceptionUsedForMessage = ex2;
				text = ex2.Message;
			}
			else if (ex5 != null)
			{
				exceptionUsedForMessage = ex5;
				text = SPResource.GetString("PageModified");
			}
			else if (ex3 != null)
			{
				exceptionUsedForMessage = ex3;
				text = ((!renderForEdit && ex3.VirtualPath != null) ? SPResource.GetString("HttpParseExceptionMessage", ex3.VirtualPath, ex3.Message) : ex3.Message);
			}
			else if (ex7 != null)
			{
				exceptionUsedForMessage = ex7;
				text = ex7.Message;
			}
			else if (ex6 is HttpCompileException)
			{
				exceptionUsedForMessage = ex6;
				HttpCompileException ex9 = ex6 as HttpCompileException;
				CompilerResults results = ex9.Results;
				string text2 = string.Empty;
				if (results != null && results.Errors != null)
				{
					foreach (CompilerError error in results.Errors)
					{
						if (!error.IsWarning)
						{
							text2 = error.ErrorText;
							break;
						}
					}
				}
				text = ((!renderForEdit) ? SPResource.GetString("HttpCompileExceptionMessage", text2) : text2);
			}
			else if (ex6 is FileNotFoundException || ex6 is DirectoryNotFoundException)
			{
				exceptionUsedForMessage = ex6;
				text = SPResource.GetString("FileNotFound");
			}
		}
		if (string.IsNullOrEmpty(text))
		{
			text = ((!string.IsNullOrEmpty(genericErrorText)) ? genericErrorText : SPResource.GetString("GenericWebPartError"));
		}
		return text;
	}

	internal static string GetStringFromContextOrQueryString(string key)
	{
		HttpContext current = HttpContext.Current;
		string text = null;
		if (current.Items[key] is string result)
		{
			return result;
		}
		if (current.User != null && current.User.Identity != null && current.User.Identity.IsAuthenticated)
		{
			return SPRequestParameterUtility.GetValue<string>(current.Request, key);
		}
		return null;
	}

	/// <summary>Returns a Boolean value that indicates whether the version of the browser is later than Internet Explorer 5.0 or Netscape Navigator 6.0, based on the HTTP context of the request.</summary>
	/// <returns>If true, the browser is a later version; otherwise, false. </returns>
	/// <param name="context">A System.Web.HttpContext object that represents the context of the request.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static bool IsUplevelBrowser(HttpContext context)
	{
		if (context == null)
		{
			context = HttpContext.Current;
		}
		bool flag = context != null;
		if (flag)
		{
			object obj = context.Items["UplevelBrowser"];
			if (obj != null)
			{
				return (bool)obj;
			}
		}
		bool flag2 = false;
		BrowserType browserType = Microsoft.SharePoint.WebPartPages.Utility.GetBrowserType(context);
		flag2 = ((browserType == BrowserType.Type1 || browserType == BrowserType.Type2) ? true : false);
		if (flag)
		{
			context.Items["UplevelBrowser"] = flag2;
		}
		return flag2;
	}

	/// <summary>Returns the identifier (ID) of the site user based on the specified e-mail address.</summary>
	/// <returns>A string that contains the ID. </returns>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</param>
	/// <param name="email">A string that contains the e-mail address.</param>
	[Obsolete("Use SPUtility.ResolvePrincipal instead")]
	public static string GetIdentifierFromEmail(SPWeb web, string email)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return GuessLoginNameFromEmail(web.Site, email);
	}

	/// <summary>Returns the display name and e-mail address that are used in Windows NT for a user on the specified site.</summary>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site collection.</param>
	/// <param name="login">A string that contains the user name of the user.</param>
	/// <param name="displayName">A string that contains the display name of the user.</param>
	/// <param name="email">A string that contains the e-mail address of the user.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void GetNTFullNameandEmailfromLogin(SPWeb web, string login, out string displayName, out string email)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		GetNTFullNameandEmailfromLogin(web.Request, login, out displayName, out email);
	}

	/// <summary>Returns the display name and e-mail address that are used in Windows NT for a specified user on the server or server farm.</summary>
	/// <param name="globalAdmin">A <see cref="T:Microsoft.SharePoint.Administration.SPGlobalConfig" /> object that represents global administrative settings for the server or server farm.</param>
	/// <param name="login">A string that contains the user name of the user.</param>
	/// <param name="displayName">A string that contains the display name of the user.</param>
	/// <param name="email">A string that contains the e-mail address of the user.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void GetNTFullNameandEmailfromLogin(SPGlobalAdmin globalAdmin, string login, out string displayName, out string email)
	{
		if (globalAdmin == null)
		{
			throw new ArgumentNullException("globalAdmin");
		}
		GetNTFullNameandEmailfromLogin(globalAdmin.Request, login, out displayName, out email);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	private static void GetNTFullNameandEmailfromLogin(SPRequest request, string login, out string displayName, out string email)
	{
		SPGlobal.FilterBlankSize(login, 251, "login");
		if (!request.GetNTFullNameandEmailfromLogin(login, out displayName, out email))
		{
			throw new SPException(SPResource.GetString("CantGetFullNameOrEmailFromLogin", login));
		}
	}

	/// <param name="web"></param>
	/// <param name="login"></param>
	/// <param name="displayName"></param>
	/// <param name="email"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void GetFullNameandEmailfromLogin(SPWeb web, string login, out string displayName, out string email)
	{
		if (web == null || web.Site == null || web.Site.IisSettings == null)
		{
			throw new ArgumentNullException("web");
		}
		if (web.Site.WebApplication.UseClaimsAuthentication)
		{
			SPClaim sPClaim = null;
			try
			{
				sPClaim = SPClaimEncodingManager.DecodeClaim(login);
			}
			catch (ArgumentException innerEx)
			{
				throw new SPException(SPResource.GetString("CantGetFullNameOrEmailFromLogin", login), innerEx);
			}
			PickerEntity[] array = SPClaimProviderOperations.Resolve(new Uri(web.Site.Url), SPClaimProviderOperationOptions.None, null, new string[1] { SPClaimEntityTypes.User }, sPClaim);
			if (array == null || array.Length != 1)
			{
				throw new SPException(SPResource.GetString("CantGetFullNameOrEmailFromLogin", login));
			}
			displayName = array[0].DisplayText;
			email = (string)array[0].EntityData[PeopleEditorEntityDataKeys.Email];
		}
		else
		{
			GetFullNameandEmailfromLogin(web.Site.IisSettings.AuthenticationMode, web.Request, login, out displayName, out email);
		}
	}

	/// <param name="globalAdmin"></param>
	/// <param name="login"></param>
	/// <param name="displayName"></param>
	/// <param name="email"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void GetFullNameandEmailfromLogin(SPGlobalAdmin globalAdmin, string login, out string displayName, out string email)
	{
		if (globalAdmin == null)
		{
			throw new ArgumentNullException("globalAdmin");
		}
		GetFullNameandEmailfromLogin(AuthenticationMode.Windows, globalAdmin.Request, login, out displayName, out email);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	private static void GetFullNameandEmailfromLogin(AuthenticationMode authMode, SPRequest request, string login, out string displayName, out string email)
	{
		if (AuthenticationMode.Windows != authMode)
		{
			string[] array = login.Split(':');
			if (array.Length != 2 || array[0] != Membership.Provider.Name)
			{
				throw new SPException(SPResource.GetString("CannotFindUser"));
			}
			MembershipUser user = Membership.GetUser(array[1]);
			email = user.Email;
			displayName = user.UserName;
		}
		else
		{
			GetNTFullNameandEmailfromLogin(request, login, out displayName, out email);
		}
	}

	internal static bool IsDutyOfCarePeoplePicker()
	{
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.DisableSearchPeoplePicker))
		{
			return false;
		}
		return IsDutyOfCarePeoplePickerTenant();
	}

	private static bool IsDutyOfCarePeoplePickerTenant()
	{
		bool value = false;
		SPSiteSubscription sPSiteSubscription = null;
		if ((sPSiteSubscription = GetSubscriptionFromSPContextOrDefault()) == null)
		{
			ULS.SendTraceTag(7963024u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "IsDutyOfCarePeoplePickerTenant:Could not get site subscription.");
		}
		else
		{
			try
			{
				SPSiteSubscriptionSettings sPSiteSubscriptionSettings = null;
				if ((sPSiteSubscriptionSettings = SPSiteSubscriptionSettings.GetSettings(sPSiteSubscription)) == null)
				{
					ULS.SendTraceTag(7685070u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "IsDutyOfCarePeoplePickerTenant:Could not get site subscription settings object. Subscription: '{0}',  Key: '{1}'.", sPSiteSubscription.Id, "DutyOfCarePeoplePicker");
				}
				else if (!sPSiteSubscriptionSettings.TryGetProperty("DutyOfCarePeoplePicker", out value))
				{
					ULS.SendTraceTag(7685071u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "IsDutyOfCarePeoplePickerTenant:Could not get site subscription settings key value. Subscription: '{0}',  Key: '{1}'.", sPSiteSubscription.Id, "DutyOfCarePeoplePicker");
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7685072u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "IsDutyOfCarePeoplePickerTenant: Exception getting SubscriptionSettings or key value. Message: '{0}'.", ex.Message);
			}
		}
		return value;
	}

	private static SPSiteSubscription GetSubscriptionFromSPContextOrDefault()
	{
		SPSiteSubscription result = null;
		if (!SPContext.IsCurrentContextInitialized)
		{
			ULS.SendTraceTag(7963025u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "GetSubscription:Could not get site subscription because context not initialized.");
		}
		else if (SPContext.Current == null)
		{
			ULS.SendTraceTag(7963026u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "GetSubscription:Could not get site subscription because SPContext.Current is null.");
		}
		else if (SPContext.Current.Site == null)
		{
			ULS.SendTraceTag(7963027u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.High, "GetSubscription:Could not get site subscription because Site is null.");
		}
		else
		{
			try
			{
				result = SPContext.Current.SiteSubscription;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7963028u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "GetSubscription:Could not get site subscription because SPContext.Current.SiteSubscription threw '{0}'.", ex.Message);
			}
		}
		return result;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.InterfaceType)]
	public static IList<SPPrincipalInfo> SearchPrincipals(SPWebApplication webApp, SPUrlZone? urlZone, string input, SPPrincipalType scopes, SPPrincipalSource sources, int maxCount, out bool reachMaxCount)
	{
		reachMaxCount = false;
		if (input == null)
		{
			throw new ArgumentNullException("input");
		}
		input = input.Trim();
		if (maxCount <= 0 || scopes == SPPrincipalType.None || sources == SPPrincipalSource.None || string.IsNullOrEmpty(input))
		{
			return new List<SPPrincipalInfo>();
		}
		ICollection<SPUrlZone> collection = null;
		if (urlZone.HasValue)
		{
			collection = new List<SPUrlZone>();
			collection.Add(urlZone.Value);
		}
		else if (webApp != null && webApp.IisSettings != null)
		{
			collection = webApp.IisSettings.Keys;
		}
		List<SPPrincipalResolver> resolvers = SPUserUtility.CreatePrincipalResolvers(webApp, collection, urlZone, null, null, alwaysAddWindowsResolver: false, includeUpnInOperations: false);
		return SearchPrincipalFromResolvers(resolvers, input, scopes, sources, null, maxCount, out reachMaxCount, null);
	}

	[ClientCallableMethod(Name = "SearchPrincipalsUsingContextWeb", ClientLibraryTargets = ClientLibraryTargets.RESTful, OperationType = OperationType.Read)]
	internal static IList<SPPrincipalInfo> SearchPrincipalsUsingContextWeb([ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 255)][ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string input, SPPrincipalType scopes, SPPrincipalSource sources, string groupName, int maxCount)
	{
		SPWeb web = SPContext.Current.Web;
		if (web == null)
		{
			throw new SPException(SPResource.GetString("ContextWebNotFound"));
		}
		SPGroupCollection siteGroups = web.SiteGroups;
		SPUserCollection usersContainer = null;
		if (!string.IsNullOrEmpty(groupName))
		{
			SPGroup sPGroup = siteGroups[groupName];
			if (sPGroup != null)
			{
				usersContainer = sPGroup.Users;
			}
		}
		return SearchPrincipals_Client(web, input, scopes, sources, usersContainer, maxCount);
	}

	/// <param name="webApp"></param>
	/// <param name="input"></param>
	/// <param name="scopes"></param>
	/// <param name="maxCount"></param>
	/// <param name="reachMaxCount"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public static IList<SPPrincipalInfo> SearchWindowsPrincipals(SPWebApplication webApp, string input, SPPrincipalType scopes, int maxCount, out bool reachMaxCount)
	{
		return SearchWindowsPrincipals(webApp, input, includeUpnInOperations: false, scopes, maxCount, out reachMaxCount);
	}

	internal static IList<SPPrincipalInfo> SearchWindowsPrincipals(SPWebApplication webApp, string input, bool includeUpnInOperations, SPPrincipalType scopes, int maxCount, out bool reachMaxCount)
	{
		reachMaxCount = false;
		if (input == null)
		{
			throw new ArgumentNullException("input");
		}
		input = input.Trim();
		if (maxCount <= 0 || scopes == SPPrincipalType.None || string.IsNullOrEmpty(input))
		{
			return new List<SPPrincipalInfo>();
		}
		ICollection<SPUrlZone> urlZones = new List<SPUrlZone>();
		List<SPPrincipalResolver> resolvers = SPUserUtility.CreatePrincipalResolvers(webApp, urlZones, null, null, null, alwaysAddWindowsResolver: true, includeUpnInOperations);
		return SearchPrincipalFromResolvers(resolvers, input, scopes, SPPrincipalSource.Windows, null, maxCount, out reachMaxCount, null);
	}

	[ClientCallable(Name = "SearchPrincipals", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	internal static IList<SPPrincipalInfo> SearchPrincipals_Client([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPWeb web, [ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 255)][ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string input, SPPrincipalType scopes, SPPrincipalSource sources, SPUserCollection usersContainer, int maxCount)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		List<SPPrincipalInfo> list = new List<SPPrincipalInfo>();
		ClientPeoplePickerQueryParameters clientPeoplePickerQueryParameters = new ClientPeoplePickerQueryParameters();
		clientPeoplePickerQueryParameters.AllowEmailAddresses = false;
		clientPeoplePickerQueryParameters.AllowMultipleEntities = true;
		clientPeoplePickerQueryParameters.MaximumEntitySuggestions = maxCount;
		clientPeoplePickerQueryParameters.PrincipalType = scopes;
		clientPeoplePickerQueryParameters.PrincipalSource = sources;
		clientPeoplePickerQueryParameters.QueryString = input;
		clientPeoplePickerQueryParameters.Web = web;
		if (usersContainer != null && usersContainer.UserCollectionType == SPUserCollectionType.UCT_GroupUsers && usersContainer.WithinGroup != null)
		{
			clientPeoplePickerQueryParameters.SharePointGroup = usersContainer.WithinGroup;
			clientPeoplePickerQueryParameters.SharePointGroupID = usersContainer.WithinGroup.ID;
		}
		List<PickerEntity> list2 = ClientPeoplePicker.ClientPeoplePickerSearchUser_Client(clientPeoplePickerQueryParameters);
		if (list2 != null)
		{
			foreach (PickerEntity item in list2)
			{
				SPPrincipalInfo principalInfoFromPickerEntity = GetPrincipalInfoFromPickerEntity(null, inputIsEmailOnly: false, item);
				if (!principalInfoFromPickerEntity.IsShareByEmailGuestUser && (usersContainer == null || usersContainer.GetByLoginNoThrow(principalInfoFromPickerEntity.LoginName) != null))
				{
					list.Add(principalInfoFromPickerEntity);
				}
			}
		}
		return list;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.InterfaceType)]
	public static IList<SPPrincipalInfo> SearchPrincipals(SPWeb web, string input, SPPrincipalType scopes, SPPrincipalSource sources, SPUserCollection usersContainer, int maxCount, out bool reachMaxCount)
	{
		return SearchPrincipals(web, input, includeUpnInOperations: false, scopes, sources, usersContainer, maxCount, out reachMaxCount);
	}

	internal static IList<SPPrincipalInfo> SearchPrincipals(SPWeb web, string input, bool includeUpnInOperations, SPPrincipalType scopes, SPPrincipalSource sources, SPUserCollection usersContainer, int maxCount, out bool reachMaxCount)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (input == null)
		{
			throw new ArgumentNullException("input");
		}
		if (!web.DoesUserHavePermissions(SPBasePermissions.BrowseUserInfo))
		{
			UnauthorizedAccessException ex = new UnauthorizedAccessException();
			SPGlobal.HandleUnauthorizedAccessException(ex);
			throw ex;
		}
		if (web.Site == null || web.Site.WebApplication == null || web.Site.WebApplication.PeoplePickerSettings == null)
		{
			throw new ArgumentNullException("web");
		}
		if (web.IsADAccountCreationMode || web.Site.WebApplication.PeoplePickerSettings.OnlySearchWithinSiteCollection)
		{
			sources = SPPrincipalSource.UserInfoList;
		}
		else if ((sources & SPPrincipalSource.Windows) != SPPrincipalSource.None && web.Site.IisSettings != null && web.Site.IisSettings.AuthenticationMode != AuthenticationMode.Windows && !web.Site.IisSettings.UseClaimsAuthentication && web.Site.WebApplication.PeoplePickerSettings.NoWindowsAccountsForNonWindowsAuthenticationMode)
		{
			sources ^= SPPrincipalSource.Windows;
		}
		reachMaxCount = false;
		input = input.Trim();
		if (maxCount <= 0 || scopes == SPPrincipalType.None || sources == SPPrincipalSource.None || string.IsNullOrEmpty(input))
		{
			return new List<SPPrincipalInfo>();
		}
		Dictionary<SPPrincipalInfo, bool> dictionary = new Dictionary<SPPrincipalInfo, bool>(SPPrincipalInfoEqualityComparer.EqualityComparer);
		if ((sources & SPPrincipalSource.UserInfoList) != SPPrincipalSource.None && (scopes & (SPPrincipalType.User | SPPrincipalType.SecurityGroup | SPPrincipalType.SharePointGroup)) != SPPrincipalType.None)
		{
			try
			{
				if (IsDutyOfCarePeoplePicker())
				{
					ULS.SendTraceTag(7963029u, ULSCat.msoulscat_WSS_Search, ULSTraceLevel.Medium, "SearchPrincipals: DutyOfCarePeoplePicker is true, therefore not searching for entities in UserInfo");
				}
				else
				{
					List<SPPrincipalInfo> list = SPUserUtility.SearchUserInfoList(web, input, scopes, usersContainer, maxCount, out reachMaxCount);
					if (reachMaxCount || list.Count >= maxCount)
					{
						return SortPrincipalInfo(list);
					}
					foreach (SPPrincipalInfo item in list)
					{
						if (!dictionary.ContainsKey(item))
						{
							dictionary.Add(item, value: true);
						}
					}
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(926049590u, ULSCat.msoulscat_WSS_Search, ULSTraceLevel.Medium, "Error in searching user '{0}' in user info list: {1}.", input, ex2);
			}
		}
		List<SPPrincipalResolver> resolvers = SPUserUtility.CreatePrincipalResolvers(web.Site.WebApplication, web.Site.WebApplication.IisSettings.Keys, web.Site.Zone, null, web.GetSiteUserAccountDirectoryPath(), alwaysAddWindowsResolver: false, includeUpnInOperations);
		return SearchPrincipalFromResolvers(resolvers, input, scopes, sources, usersContainer, maxCount, out reachMaxCount, dictionary);
	}

	[DirectoryServicesPermission(SecurityAction.Assert, Unrestricted = true)]
	private static IList<SPPrincipalInfo> SearchPrincipalFromResolvers(List<SPPrincipalResolver> resolvers, string input, SPPrincipalType scopes, SPPrincipalSource sources, SPUserCollection usersContainer, int maxCount, out bool reachMaxCount, Dictionary<SPPrincipalInfo, bool> usersDict)
	{
		reachMaxCount = false;
		if (usersDict == null)
		{
			usersDict = new Dictionary<SPPrincipalInfo, bool>(SPPrincipalInfoEqualityComparer.EqualityComparer);
		}
		for (int i = 0; i < resolvers.Count; i++)
		{
			SPPrincipalResolver sPPrincipalResolver = resolvers[i];
			try
			{
				if (sPPrincipalResolver.SupportsPrincipal(scopes, sources))
				{
					bool reachMaxCount2 = false;
					List<SPPrincipalInfo> list = sPPrincipalResolver.SearchPrincipals(input, scopes, sources, usersContainer, maxCount, out reachMaxCount2);
					for (int j = 0; j < list.Count; j++)
					{
						if (usersDict.ContainsKey(list[j]))
						{
							continue;
						}
						usersDict.Add(list[j], value: true);
						if (usersDict.Count >= maxCount)
						{
							if (reachMaxCount2 || j != list.Count - 1)
							{
								reachMaxCount = true;
							}
							break;
						}
					}
				}
			}
			catch (Exception ex)
			{
				string text = StackTraceString(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium);
				ULS.SendTraceTag(926049591u, ULSCat.msoulscat_WSS_Search, ULSTraceLevel.Medium, "Error in resolving user. User: '{0}', ResolverInformation: '{1}', Exception: '{2}', ExceptionStackTrace: '{3}', CurrentStack: '{4}'.", input, (sPPrincipalResolver == null) ? string.Empty : sPPrincipalResolver.Information, ex, ex.StackTrace, text ?? string.Empty);
			}
			if (usersDict.Count >= maxCount)
			{
				if (i != resolvers.Count - 1)
				{
					reachMaxCount = true;
				}
				break;
			}
		}
		return SortPrincipalInfo(usersDict.Keys);
	}

	private static IList<SPPrincipalInfo> SortPrincipalInfo(IEnumerable<SPPrincipalInfo> principals)
	{
		SortedList<string, SPPrincipalInfo> sortedList = new SortedList<string, SPPrincipalInfo>();
		foreach (SPPrincipalInfo principal in principals)
		{
			string text = principal.LoginName.ToLowerInvariant();
			string key = principal.DisplayName + " " + text + principal.IsSharePointGroup;
			if (!sortedList.ContainsKey(key))
			{
				sortedList.Add(key, principal);
			}
		}
		return sortedList.Values;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static SPPrincipalInfo ResolvePrincipal(SPWebApplication webApp, SPUrlZone? urlZone, string input, SPPrincipalType scopes, SPPrincipalSource sources, bool inputIsEmailOnly)
	{
		bool flag = webApp != null && webApp.IisSettings.Count == 0;
		if (!flag && webApp != null && webApp.UseClaimsAuthentication && SPGlobal.IsSPO)
		{
			Uri responseUri = webApp.GetResponseUri(SPUrlZone.Default);
			ULS.SendTraceTag(5002524u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Checking if this is a claims web app with no root site collection.  Url of web app is '{0}'.", responseUri.ToString());
			flag = !SPSite.Exists(responseUri);
			ULS.SendTraceTag(5002525u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Root site {0}.", flag ? "does not exist" : "exists");
		}
		return ResolvePrincipalInternal(null, webApp, urlZone, input, scopes, sources, null, inputIsEmailOnly, flag);
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public static string GetCurrentUserEmailAddresses()
	{
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		SPUser currentUser = contextWeb.CurrentUser;
		if (currentUser == null)
		{
			return string.Empty;
		}
		return currentUser.Email ?? string.Empty;
	}

	private static string TryToAppendSlashToURL(string url)
	{
		if (string.IsNullOrEmpty(url))
		{
			return url;
		}
		string text = url;
		string fileName = Path.GetFileName(text);
		if ((string.IsNullOrEmpty(fileName) || fileName.IndexOf('.') == -1) && !text.EndsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			text += "/";
		}
		return text;
	}

	[ClientCallableMethod(Name = "CreateEmailBodyForInvitation", CacheReturnValue = false)]
	[ClientCallable]
	public static string CreateEmailBodyForInvitation(string pageAddress)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (!string.IsNullOrEmpty(pageAddress))
		{
			Uri uri = new Uri(pageAddress);
			string value = SPMobileUtility.GenerateExternalUrl(SPHttpUtility.UrlPathDecode(uri.AbsolutePath, allowHashParameter: true));
			if (!string.IsNullOrEmpty(value))
			{
				stringBuilder.Append(value);
			}
			else
			{
				stringBuilder.Append(pageAddress);
			}
		}
		return stringBuilder.ToString();
	}

	internal static void InitializePeopleEditor(PeopleEditor pkr, SPFieldUser fieldUser)
	{
		pkr.AllowEmpty = !fieldUser.Required;
		pkr.MultiSelect = fieldUser.AllowMultipleValues;
		SPGroup selectionGroupObject = fieldUser.SelectionGroupObject;
		string text = null;
		if (selectionGroupObject != null)
		{
			text = selectionGroupObject.Name;
		}
		if (!string.IsNullOrEmpty(text))
		{
			pkr.SharePointGroup = text;
		}
		pkr.SelectionSet = fieldUser.PrincipalAccountType;
	}

	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public static string GetPeoplePickerURL([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPWeb web, [ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPFieldUser fieldUser)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (fieldUser == null)
		{
			throw new ArgumentNullException("fieldUser");
		}
		PeopleEditor peopleEditor = new PeopleEditor();
		InitializePeopleEditor(peopleEditor, fieldUser);
		string text = web.ServerRelativeUrl;
		if (!text.EndsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			text += "/";
		}
		text = text + GetLayoutsFolder(web) + "/";
		return text + PickerDialog.GetPickerDialogPage(peopleEditor, typeof(PeoplePickerDialog), "", null, ContextImagesRoot + "ppeople.gif");
	}

	[ClientCallableExceptionConstraint(FixedId = "accessdenied", ErrorType = typeof(UnauthorizedAccessException), Condition = "User does not have permission to Browse UserInfo list.")]
	[ClientCallableMethod(Name = "ResolvePrincipalInCurrentContext", ClientLibraryTargets = ClientLibraryTargets.RESTful, CacheReturnValue = false)]
	internal static SPPrincipalInfo ResolvePrincipalInCurrentContext([ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 255)] string input, SPPrincipalType scopes, SPPrincipalSource sources, bool inputIsEmailOnly, bool addToUserInfoList, bool matchUserInfoList = false)
	{
		SPWeb web = SPContext.Current.Web;
		if (web == null)
		{
			ULS.SendTraceTag(6354512u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Unexpected, "Current context SPWeb is null.");
			throw new SPException(SPResource.GetString("ContextWebNotFound"));
		}
		return ResolvePrincipal(web, input, scopes, sources, inputIsEmailOnly, addToUserInfoList, matchUserInfoList);
	}

	internal static SPPrincipalInfo ResolvePrincipal(SPWeb web, string input, SPPrincipalType scopes, SPPrincipalSource sources, bool inputIsEmailOnly, bool addToUserInfoList, bool matchUserInfoList)
	{
		string text = null;
		if (web == null)
		{
			throw new SPException(SPResource.GetString("ContextWebNotFound"));
		}
		if (input != null)
		{
			text = input;
			input = input.Trim();
		}
		else
		{
			text = "null";
		}
		if (matchUserInfoList && SPPrincipalType.User != (SPPrincipalType.User & scopes) && SPPrincipalType.SecurityGroup != (SPPrincipalType.SecurityGroup & scopes))
		{
			ULS.SendTraceTag(6354513u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.High, "Request is asking for match to be in the user info list but the scopes indicate that we aren't looking for items that can be in the user info list. SPWeb: '{0}', Input: '{1}', Scopes: '{2}', Sources: '{3}', InputIsEmailOnly: '{4}', AddToUserInfoList: '{5}', MatchUserInfoList: '{6}'.", web.ID, text, scopes, sources, inputIsEmailOnly, addToUserInfoList, matchUserInfoList);
		}
		if (matchUserInfoList && !addToUserInfoList && SPPrincipalSource.UserInfoList != (sources & SPPrincipalSource.UserInfoList))
		{
			ULS.SendTraceTag(6354514u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.High, "Request is asking for match to be in the user info list but the sources don't include the user info list and we aren't adding the match to the user info list. SPWeb: '{0}', Input: '{1}', Scopes: '{2}', Sources: '{3}', InputIsEmailOnly: '{4}', AddToUserInfoList: '{5}', MatchUserInfoList: '{6}'.", web.ID, text, scopes, sources, inputIsEmailOnly, addToUserInfoList, matchUserInfoList);
		}
		SPPrincipalInfo sPPrincipalInfo = ResolvePrincipal(web, input, scopes, sources, null, inputIsEmailOnly);
		if (addToUserInfoList && sPPrincipalInfo != null && sPPrincipalInfo.PrincipalId < 0 && (SPPrincipalType.User == sPPrincipalInfo.PrincipalType || SPPrincipalType.SecurityGroup == sPPrincipalInfo.PrincipalType))
		{
			SPPrincipalInfo sPPrincipalInfo2 = sPPrincipalInfo;
			web.SiteUsers.Add(sPPrincipalInfo.LoginName, sPPrincipalInfo.Email, sPPrincipalInfo.DisplayName, string.Empty);
			sPPrincipalInfo = ResolvePrincipal(web, matchUserInfoList ? sPPrincipalInfo.LoginName : input, sPPrincipalInfo.PrincipalType, matchUserInfoList ? SPPrincipalSource.UserInfoList : sources, null, inputIsEmailOnly);
			if (sPPrincipalInfo == null)
			{
				ULS.SendTraceTag(6354515u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Unexpected, "No match for resolve operation after just adding item. SPWeb: '{0}', Input: '{1}', Scopes: '{2}', Sources: '{3}', InputIsEmailOnly: '{4}', AddToUserInfoList: '{5}', MatchUserInfoList: '{6}', AddedItemLoginName: '{7}'.", web.ID, text, scopes, sources, inputIsEmailOnly, addToUserInfoList, matchUserInfoList, sPPrincipalInfo2.LoginName);
			}
		}
		if (sPPrincipalInfo != null && matchUserInfoList && sPPrincipalInfo.PrincipalId < 0 && string.Compare(input, sPPrincipalInfo.LoginName, StringComparison.OrdinalIgnoreCase) != 0 && (sPPrincipalInfo.PrincipalType == SPPrincipalType.User || sPPrincipalInfo.PrincipalType == SPPrincipalType.SecurityGroup))
		{
			ULS.SendTraceTag(6354521u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Found prinicpal but not a match in user info list so re-running resolve. SPWeb: '{0}', Input: '{1}', Scopes: '{2}', Sources: '{3}', InputIsEmailOnly: '{4}', AddToUserInfoList: '{5}', MatchUserInfoList: '{6}', MatchPrincipalId: '{7}', MatchLoginName: '{8}'.", web.ID, text, scopes, sources, inputIsEmailOnly, addToUserInfoList, matchUserInfoList, sPPrincipalInfo.PrincipalId, sPPrincipalInfo.LoginName);
			SPPrincipalInfo sPPrincipalInfo3 = ResolvePrincipal(web, sPPrincipalInfo.LoginName, sPPrincipalInfo.PrincipalType, SPPrincipalSource.UserInfoList, null, inputIsEmailOnly);
			if (sPPrincipalInfo3 != null)
			{
				ULS.SendTraceTag(6697890u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Found prinicpal from user info list. SPWeb: '{0}', Input: '{1}', Scopes: '{2}', Sources: '{3}', InputIsEmailOnly: '{4}', AddToUserInfoList: '{5}', MatchUserInfoList: '{6}', MatchPrincipalId: '{7}', MatchLoginName: '{8}'.", web.ID, text, scopes, sources, inputIsEmailOnly, addToUserInfoList, matchUserInfoList, sPPrincipalInfo3.PrincipalId, sPPrincipalInfo3.LoginName);
				sPPrincipalInfo = sPPrincipalInfo3;
			}
			else
			{
				ULS.SendTraceTag(6697891u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Match was not found from user info list so using previous result. SPWeb: '{0}', Input: '{1}', Scopes: '{2}', Sources: '{3}', InputIsEmailOnly: '{4}', AddToUserInfoList: '{5}', MatchUserInfoList: '{6}', MatchPrincipalId: '{7}', MatchLoginName: '{8}'.", web.ID, text, scopes, sources, inputIsEmailOnly, addToUserInfoList, matchUserInfoList, sPPrincipalInfo.PrincipalId, sPPrincipalInfo.LoginName);
			}
		}
		else if (sPPrincipalInfo == null)
		{
			ULS.SendTraceTag(6354516u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "No match for resolve operation. SPWeb: '{0}', Input: '{1}', Scopes: '{2}', Sources: '{3}', InputIsEmailOnly: '{4}', AddToUserInfoList: '{5}', MatchUserInfoList: '{6}'.", web.ID, text, scopes, sources, inputIsEmailOnly, addToUserInfoList, matchUserInfoList);
		}
		else if (!matchUserInfoList)
		{
			ULS.SendTraceTag(6354517u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Verbose, "Match user to be in user info list is not enabled for this operation so go with the found item. SPWeb: '{0}', Input: '{1}', Scopes: '{2}', Sources: '{3}', InputIsEmailOnly: '{4}', AddToUserInfoList: '{5}', MatchUserInfoList: '{6}', MatchLoginName: '{7}'.", web.ID, text, scopes, sources, inputIsEmailOnly, addToUserInfoList, matchUserInfoList, sPPrincipalInfo.LoginName);
		}
		else if (-1 != sPPrincipalInfo.PrincipalId)
		{
			ULS.SendTraceTag(6354518u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Verbose, "Match found in user info list.SPWeb: '{0}', Input: '{1}', Scopes: '{2}', Sources: '{3}', InputIsEmailOnly: '{4}', AddToUserInfoList: '{5}', MatchUserInfoList: '{6}', MatchPrincipalId: '{7}', MatchLoginName: '{8}'.", web.ID, text, scopes, sources, inputIsEmailOnly, addToUserInfoList, matchUserInfoList, sPPrincipalInfo.PrincipalId, sPPrincipalInfo.LoginName);
		}
		else if (string.IsNullOrEmpty(input) || string.Equals(input, sPPrincipalInfo.LoginName, StringComparison.OrdinalIgnoreCase))
		{
			ULS.SendTraceTag(6354519u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Match was found with fully qualified input but it wasn't in the user info list. SPWeb: '{0}', Input: '{1}', Scopes: '{2}', Sources: '{3}', InputIsEmailOnly: '{4}', AddToUserInfoList: '{5}', MatchUserInfoList: '{6}',  PrincipalLoginName: '{7}'.", web.ID, text, scopes, sources, inputIsEmailOnly, addToUserInfoList, matchUserInfoList, sPPrincipalInfo.LoginName);
		}
		else if (SPPrincipalType.User != sPPrincipalInfo.PrincipalType && SPPrincipalType.SecurityGroup != sPPrincipalInfo.PrincipalType)
		{
			ULS.SendTraceTag(6354520u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Match was found but it is of a type that can't be from the user info list. SPWeb: '{0}', Input: '{1}', Scopes: '{2}', Sources: '{3}', InputIsEmailOnly: '{4}', AddToUserInfoList: '{5}', MatchUserInfoList: '{6}', PrincipalType: '{7}', PrincipalLoginName: '{8}'.", web.ID, text, scopes, sources, inputIsEmailOnly, addToUserInfoList, matchUserInfoList, sPPrincipalInfo.PrincipalType, sPPrincipalInfo.LoginName);
		}
		return sPPrincipalInfo;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static SPPrincipalInfo ResolvePrincipal(SPWeb web, string input, SPPrincipalType scopes, SPPrincipalSource sources, SPUserCollection usersContainer, bool inputIsEmailOnly)
	{
		if (web == null || web.Site == null || web.Site.WebApplication == null || web.Site.WebApplication.IisSettings == null)
		{
			throw new ArgumentNullException();
		}
		bool alwaysAddWindowsResolver = web.Site.WebApplication.IisSettings.Count == 0;
		if (!web.DoesUserHavePermissions(SPBasePermissions.BrowseUserInfo))
		{
			UnauthorizedAccessException ex = new UnauthorizedAccessException();
			SPGlobal.HandleUnauthorizedAccessException(ex);
			throw ex;
		}
		if (web.IsADAccountCreationMode)
		{
			sources = SPPrincipalSource.UserInfoList;
		}
		else if ((sources & SPPrincipalSource.Windows) != SPPrincipalSource.None && web.Site.IisSettings != null && web.Site.IisSettings.AuthenticationMode != AuthenticationMode.Windows && web.Site.WebApplication.PeoplePickerSettings != null && web.Site.WebApplication.PeoplePickerSettings.NoWindowsAccountsForNonWindowsAuthenticationMode)
		{
			sources ^= SPPrincipalSource.Windows;
		}
		SPPrincipalInfo sPPrincipalInfo = ResolvePrincipalInternal(web, null, null, input, scopes, sources, usersContainer, inputIsEmailOnly, alwaysAddWindowsResolver);
		if (usersContainer != null && sPPrincipalInfo != null && sPPrincipalInfo.PrincipalType != SPPrincipalType.SharePointGroup)
		{
			SPUser byLoginNoThrow = usersContainer.GetByLoginNoThrow(sPPrincipalInfo.LoginName);
			if (byLoginNoThrow == null)
			{
				return null;
			}
		}
		return sPPrincipalInfo;
	}

	internal static SPPrincipalInfo ResolvePrincipal(SPWeb web, string input, SPPrincipalType scopes, string[] entityTypes, SPPrincipalSource sources, SPUserCollection usersContainer, bool inputIsEmailOnly)
	{
		if (web == null)
		{
			ULS.SendTraceTag(6165281u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Unexpected, "SPWeb is null.");
			throw new ArgumentNullException("web");
		}
		if (web.Site == null)
		{
			ULS.SendTraceTag(6165282u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Unexpected, "SPWeb.Site is null. Web: '{0}'.", web.ID);
			throw new ArgumentException(null, "web");
		}
		if (null == web.Site.WebApplication)
		{
			ULS.SendTraceTag(6165283u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Unexpected, "SPWeb.Site.WebApplication is null. Web: '{0}'.", web.ID);
			throw new ArgumentException(null, "web");
		}
		if (web.Site.WebApplication.IisSettings == null)
		{
			ULS.SendTraceTag(6165312u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Unexpected, "SPWeb.Site.WebApplication.IisSettings is null. Web: '{0}'.", web.ID);
			throw new ArgumentException(null, "web");
		}
		if (!SPClaimEntityTypes.ArePrincipalTypeAndEntityTypeConsistent(scopes, entityTypes))
		{
			ULS.SendTraceTag(6165313u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Unexpected, "The scopes and entity types are not consistent. Web: '{0}'.", web.ID);
			throw new InvalidOperationException();
		}
		if (!web.DoesUserHavePermissions(SPBasePermissions.BrowseUserInfo))
		{
			ULS.SendTraceTag(6165314u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Unexpected, "User does not have permissions necessary for resolve. Web: '{0}'.", web.ID);
			UnauthorizedAccessException ex = new UnauthorizedAccessException();
			SPGlobal.HandleUnauthorizedAccessException(ex);
			throw ex;
		}
		if (web.IsADAccountCreationMode)
		{
			ULS.SendTraceTag(6165315u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Web is in AD account creation mode so setting scope to UserInfoList. Web: '{0}'.", web.ID);
			sources = SPPrincipalSource.UserInfoList;
		}
		else if ((sources & SPPrincipalSource.Windows) != SPPrincipalSource.None && web.Site.IisSettings != null && web.Site.IisSettings.AuthenticationMode != AuthenticationMode.Windows && web.Site.WebApplication.PeoplePickerSettings != null && web.Site.WebApplication.PeoplePickerSettings.NoWindowsAccountsForNonWindowsAuthenticationMode)
		{
			ULS.SendTraceTag(6165316u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Removing windows scopes. Web: '{0}'.", web.ID);
			sources ^= SPPrincipalSource.Windows;
		}
		SPPrincipalInfo sPPrincipalInfo = null;
		bool alwaysAddWindowsResolver = 0 == web.Site.WebApplication.IisSettings.Count;
		SPPrincipalEntityType types = new SPPrincipalEntityType(scopes, entityTypes);
		sPPrincipalInfo = ResolvePrincipalInternalV2(web, null, null, input, types, sources, usersContainer, inputIsEmailOnly, alwaysAddWindowsResolver);
		if (usersContainer != null && sPPrincipalInfo != null && SPPrincipalType.SharePointGroup != sPPrincipalInfo.PrincipalType && usersContainer.GetByLoginNoThrow(sPPrincipalInfo.LoginName) == null)
		{
			ULS.SendTraceTag(6165317u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Resolve item is not in users container so discarding match. Web: '{0}'.", web.ID);
			sPPrincipalInfo = null;
		}
		else if (sPPrincipalInfo == null)
		{
			ULS.SendTraceTag(6165318u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "No resolved matching item. Web: '{0}'.", web.ID);
		}
		else
		{
			ULS.SendTraceTag(6165319u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Found resolved matching item. Web: '{0}'.", web.ID);
		}
		return sPPrincipalInfo;
	}

	[ClientCallable(Name = "ResolvePrincipal", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	[ClientCallableExceptionConstraint(FixedId = "b", ErrorType = typeof(UnauthorizedAccessException), Condition = "User does not have permission to Browse UserInfo list.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static SPPrincipalInfo ResolvePrincipal_Client([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPWeb web, [ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 255)] string input, SPPrincipalType scopes, SPPrincipalSource sources, SPUserCollection usersContainer, bool inputIsEmailOnly)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		SPPrincipalInfo sPPrincipalInfo = null;
		ClientPeoplePickerQueryParameters clientPeoplePickerQueryParameters = new ClientPeoplePickerQueryParameters();
		clientPeoplePickerQueryParameters.AllowEmailAddresses = true;
		clientPeoplePickerQueryParameters.AllowMultipleEntities = false;
		clientPeoplePickerQueryParameters.MaximumEntitySuggestions = 1;
		clientPeoplePickerQueryParameters.PrincipalSource = sources;
		clientPeoplePickerQueryParameters.PrincipalType = scopes;
		clientPeoplePickerQueryParameters.QueryString = input;
		clientPeoplePickerQueryParameters.Web = web;
		if (usersContainer != null && usersContainer.UserCollectionType == SPUserCollectionType.UCT_GroupUsers && usersContainer.WithinGroup != null)
		{
			clientPeoplePickerQueryParameters.SharePointGroup = usersContainer.WithinGroup;
			clientPeoplePickerQueryParameters.SharePointGroupID = usersContainer.WithinGroup.ID;
		}
		PickerEntity pickerEntity = ClientPeoplePicker.ClientPeoplePickerResolveUser_Client(clientPeoplePickerQueryParameters);
		if (pickerEntity != null)
		{
			SPPrincipalInfo principalInfoFromPickerEntity = GetPrincipalInfoFromPickerEntity(null, inputIsEmailOnly, pickerEntity);
			if (!principalInfoFromPickerEntity.IsShareByEmailGuestUser)
			{
				sPPrincipalInfo = principalInfoFromPickerEntity;
			}
		}
		if (usersContainer != null && sPPrincipalInfo != null && sPPrincipalInfo.PrincipalType != SPPrincipalType.SharePointGroup)
		{
			SPUser byLoginNoThrow = usersContainer.GetByLoginNoThrow(sPPrincipalInfo.LoginName);
			if (byLoginNoThrow == null)
			{
				return null;
			}
		}
		return sPPrincipalInfo;
	}

	internal static bool IsClaimsAuthOperation(SPWeb web, SPWebApplication webApplication, SPPrincipalType scopes)
	{
		bool result = false;
		if (scopes == SPPrincipalType.SharePointGroup)
		{
			return false;
		}
		if (web != null)
		{
			result = web.Site.WebApplication.UseClaimsAuthentication;
		}
		else if (null != webApplication)
		{
			result = webApplication.UseClaimsAuthentication;
		}
		return result;
	}

	internal static Uri GetClaimsOperationUri(SPWeb web, SPWebApplication webApplication, SPUrlZone? urlZone)
	{
		Uri result = null;
		if (web != null)
		{
			result = new Uri(web.Url);
		}
		else if (null != webApplication)
		{
			result = webApplication.GetResponseUri(urlZone.HasValue ? urlZone.Value : SPUrlZone.Default);
			SPThreadContext.Items["SPActiveDirectoryClaimProviderIgnoreContext"] = null;
		}
		return result;
	}

	internal static SPClaimProviderOperationOptions GetClaimsOperationMode(SPWeb web, SPWebApplication webApplication, SPUrlZone? urlZone)
	{
		SPClaimProviderOperationOptions sPClaimProviderOperationOptions = SPClaimProviderOperationOptions.None;
		if (null != webApplication && !urlZone.HasValue)
		{
			sPClaimProviderOperationOptions |= SPClaimProviderOperationOptions.AllZones;
		}
		if (web != null)
		{
			sPClaimProviderOperationOptions |= SPClaimProviderOperationOptions.AllZones;
		}
		return sPClaimProviderOperationOptions;
	}

	internal static SPPrincipalInfo GetPrincipalInfoFromPickerEntity(SPPrincipalInfo user, bool inputIsEmailOnly, PickerEntity entity)
	{
		SPPrincipalInfo sPPrincipalInfo;
		if (user != null && StsCompareStrings(user.LoginName, entity.Key))
		{
			sPPrincipalInfo = user;
		}
		else
		{
			int result = -1;
			string text = entity.EntityData[PeopleEditor.PeopleInfo.SPUserId] as string;
			if (string.IsNullOrEmpty(text) || !int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out result))
			{
				text = entity.EntityData[PeopleEditor.PeopleInfo.SPGroupId] as string;
				if (!string.IsNullOrEmpty(text))
				{
					int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out result);
				}
			}
			sPPrincipalInfo = new SPPrincipalInfo((!inputIsEmailOnly) ? MatchType.AccountName : MatchType.EmailAddress, SPClaimEntityTypes.ConvertToPrincipalType(entity.EntityType), entity.Key, result, entity.EntityData[PeopleEditorEntityDataKeys.Email] as string, entity.EntityData[PeopleEditorEntityDataKeys.SIPAddress] as string, entity.EntityData[PeopleEditorEntityDataKeys.MobilePhone] as string, entity.DisplayText, entity.EntityData[PeopleEditorEntityDataKeys.Department] as string, entity.EntityData[PeopleEditorEntityDataKeys.JobTitle] as string, PeopleEditor.FIsGuestUserEntity(entity));
		}
		if (sPPrincipalInfo != null)
		{
			ULS.SendTraceTag(6133835u, ULSCat.msoulscat_WSS_DocumentSharing, ULSTraceLevel.Verbose, "SPUtility:GetPrincipalInfoFromPickerEntity: Principal Info:[MatchType={0}, PrincipalType={1},LoginName={2},Id={3},Email={4},Sip={5}]", sPPrincipalInfo.MatchType, sPPrincipalInfo.PrincipalType, sPPrincipalInfo.LoginName, sPPrincipalInfo.PrincipalId, sPPrincipalInfo.Email, sPPrincipalInfo.SIPAddress);
		}
		return sPPrincipalInfo;
	}

	internal static SPPrincipalInfo ResolvePrincipalClaims(SPWeb web, SPWebApplication webApplication, SPUrlZone? urlZone, string input, SPPrincipalType scopes, SPPrincipalSource sources, SPPrincipalInfo user, bool inputIsEmailOnly)
	{
		SPPrincipalInfo sPPrincipalInfo = null;
		PickerEntity[] array = null;
		if ((sources & SPPrincipalSource.MembershipProvider) != SPPrincipalSource.None || (sources & SPPrincipalSource.RoleProvider) != SPPrincipalSource.None)
		{
			Uri claimsOperationUri = GetClaimsOperationUri(web, webApplication, urlZone);
			SPClaimProviderOperationOptions claimsOperationMode = GetClaimsOperationMode(web, webApplication, urlZone);
			if (!inputIsEmailOnly)
			{
				array = ((!SPClaimEncodingManager.IsEncodedClaim(input)) ? SPClaimProviderOperations.Resolve(claimsOperationUri, claimsOperationMode, null, SPClaimEntityTypes.ConvertFromPrincipalType(claimsOperationUri, scopes), input) : SPClaimProviderOperations.Resolve(claimsOperationUri, claimsOperationMode, null, SPClaimEntityTypes.ConvertFromPrincipalType(claimsOperationUri, scopes), SPClaimEncodingManager.DecodeClaim(input)));
			}
			else
			{
				SPClaim resolveInput = new SPClaim(System.IdentityModel.Claims.ClaimTypes.Email, input, "http://www.w3.org/2001/XMLSchema#string", SPOriginalIssuers.Format(SPOriginalIssuerType.SecurityTokenService));
				array = SPClaimProviderOperations.Resolve(claimsOperationUri, claimsOperationMode, null, SPClaimEntityTypes.ConvertFromPrincipalType(claimsOperationUri, scopes), resolveInput);
			}
		}
		if (array != null && array.Length == 1 && array[0].MultipleMatches.Count == 0)
		{
			sPPrincipalInfo = GetPrincipalInfoFromPickerEntity(user, inputIsEmailOnly, array[0]);
		}
		if (sPPrincipalInfo == null)
		{
			sPPrincipalInfo = user;
		}
		return sPPrincipalInfo;
	}

	private static SPPrincipalInfo ResolvePrincipalClaimsV2(SPWeb web, SPWebApplication webApplication, SPUrlZone? urlZone, string input, SPPrincipalEntityType types, SPPrincipalSource sources, SPPrincipalInfo user, bool inputIsEmailOnly)
	{
		SPPrincipalInfo sPPrincipalInfo = null;
		PickerEntity[] array = null;
		string text = string.Format(CultureInfo.InvariantCulture, "Web: '{0}', WebApp: '{1}', Input: '{2}', PrincipalType: '{3}', PrincipalSource: '{4}'", (web != null) ? web.ID.ToString() : "null", (webApplication != null) ? webApplication.Id.ToString() : "null", input ?? "", types.Scopes, sources);
		if ((sources & SPPrincipalSource.MembershipProvider) != SPPrincipalSource.None || (sources & SPPrincipalSource.RoleProvider) != SPPrincipalSource.None)
		{
			Uri claimsOperationUri = GetClaimsOperationUri(web, webApplication, urlZone);
			SPClaimProviderOperationOptions claimsOperationMode = GetClaimsOperationMode(web, webApplication, urlZone);
			if (!inputIsEmailOnly)
			{
				array = ((!SPClaimEncodingManager.IsEncodedClaim(input)) ? SPClaimProviderOperations.Resolve(claimsOperationUri, claimsOperationMode, null, types.EntityTypes, input) : SPClaimProviderOperations.Resolve(claimsOperationUri, claimsOperationMode, null, types.EntityTypes, SPClaimEncodingManager.DecodeClaim(input)));
			}
			else
			{
				SPClaim resolveInput = new SPClaim(System.IdentityModel.Claims.ClaimTypes.Email, input, "http://www.w3.org/2001/XMLSchema#string", SPOriginalIssuers.Format(SPOriginalIssuerType.SecurityTokenService));
				array = SPClaimProviderOperations.Resolve(claimsOperationUri, claimsOperationMode, null, types.EntityTypes, resolveInput);
			}
		}
		if (array != null && array.Length == 1 && array[0].MultipleMatches.Count != 0)
		{
			ULS.SendTraceTag(6165320u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Verbose, "Found multiple matches from single provider for resolution. {0}.", text);
		}
		if (array != null && array.Length == 1 && array[0].MultipleMatches.Count == 0)
		{
			sPPrincipalInfo = GetPrincipalInfoFromPickerEntity(user, inputIsEmailOnly, array[0]);
			ULS.SendTraceTag(6165321u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Verbose, "Found unique match for resolution. {0}.", text);
		}
		else if (array != null && array.Length > 1)
		{
			ULS.SendTraceTag(6165322u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Found multiple matches for resolution. {0}, MatchCount: '{1}'.", text, array.Length);
		}
		if (sPPrincipalInfo == null && user != null)
		{
			sPPrincipalInfo = user;
			ULS.SendTraceTag(6165323u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Verbose, "Using user info list match for resolution. {0}.", text);
		}
		return sPPrincipalInfo;
	}

	[DirectoryServicesPermission(SecurityAction.Assert, Unrestricted = true)]
	internal static SPPrincipalInfo ResolvePrincipalInternal(SPWeb web, SPWebApplication webApp, SPUrlZone? urlZone, string input, SPPrincipalType scopes, SPPrincipalSource sources, SPUserCollection usersContainer, bool inputIsEmailOnly, bool alwaysAddWindowsResolver)
	{
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedSPResolve))
		{
			ULS.SendTraceTag(6165324u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Usinng UseEnhancedSPResolve flight code.");
			SPPrincipalEntityType types = new SPPrincipalEntityType(scopes, sources, web, webApp, urlZone);
			return ResolvePrincipalInternalV2(web, webApp, urlZone, input, types, sources, usersContainer, inputIsEmailOnly, alwaysAddWindowsResolver);
		}
		if (input != null)
		{
			input = input.Trim();
		}
		if (string.IsNullOrEmpty(input))
		{
			return null;
		}
		bool flag = IsClaimsAuthOperation(web, webApp, scopes);
		byte[] array = null;
		string text = null;
		string domainName = null;
		string userName = null;
		SPAdvApi32.SID_NAME_USE sidUse = SPAdvApi32.SID_NAME_USE.SidTypeInvalid;
		SPPrincipalResolver bySidResolver = null;
		SPWebApplication sPWebApplication = webApp;
		if (sPWebApplication == null && web != null)
		{
			sPWebApplication = web.Site.WebApplication;
		}
		if (((!flag && !inputIsEmailOnly) || (flag && alwaysAddWindowsResolver)) && (sources & (SPPrincipalSource.UserInfoList | SPPrincipalSource.Windows)) != SPPrincipalSource.None && ShouldUseSidResolver(input, sPWebApplication))
		{
			try
			{
				bool flag2 = alwaysAddWindowsResolver || sPWebApplication == null;
				if (!flag2 && sPWebApplication != null)
				{
					if (web == null && urlZone.HasValue)
					{
						flag2 = webApp.IisSettings[urlZone.Value].AuthenticationMode == AuthenticationMode.Windows;
					}
					else
					{
						foreach (SPIisSettings value in sPWebApplication.IisSettings.Values)
						{
							if (value.AuthenticationMode == AuthenticationMode.Windows)
							{
								flag2 = true;
								break;
							}
						}
					}
				}
				if (flag2)
				{
					SecurityIdentifier securityIdentifier = (SecurityIdentifier)new NTAccount(input).Translate(typeof(SecurityIdentifier));
					array = new byte[securityIdentifier.BinaryLength];
					securityIdentifier.GetBinaryForm(array, 0);
					text = PeopleEditor.GetAccountFromSid(array, out domainName, out userName, out sidUse);
					if (sidUse == SPAdvApi32.SID_NAME_USE.SidTypeWellKnownGroup && SPUserUtility.ShouldWellknownGroupBeTreatedAsUser(securityIdentifier))
					{
						sidUse = SPAdvApi32.SID_NAME_USE.SidTypeUser;
					}
					if (SPUserUtility.IsAllowedAccount(domainName, web, webApp))
					{
						bySidResolver = new SPActiveDirectoryPrincipalBySIDResolver(web, (web == null) ? webApp : web.Site.WebApplication, domainName, text, array, sidUse, bIncludeUpnInOperations: false);
					}
				}
			}
			catch (Exception)
			{
			}
		}
		SPPrincipalInfo sPPrincipalInfo = null;
		if (web != null && (sources & SPPrincipalSource.UserInfoList) != SPPrincipalSource.None)
		{
			if (IsDutyOfCarePeoplePicker())
			{
				ULS.SendTraceTag(7963030u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "ResolvePrincipalInternal: Not resolving entities through UserInfo because of DutyOfCarePeoplePicker");
			}
			else
			{
				try
				{
					sPPrincipalInfo = SPUserUtility.ResolveAgainstUserInfoList(web, input, inputIsEmailOnly, text, scopes);
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(926049592u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Error in resolving user '{0}' in userinfo list : {1}.", input, ex2);
				}
				if (sPPrincipalInfo != null && (sPPrincipalInfo.MatchType == MatchType.AccountName || sPPrincipalInfo.MatchType == MatchType.MobilePhone))
				{
					return sPPrincipalInfo;
				}
			}
		}
		if (flag)
		{
			SPPrincipalInfo sPPrincipalInfo2 = ResolvePrincipalClaims(web, webApp, urlZone, input, scopes, sources, sPPrincipalInfo, inputIsEmailOnly);
			if (sPPrincipalInfo2 != null || !alwaysAddWindowsResolver)
			{
				return sPPrincipalInfo2;
			}
			if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.DisableLegacyResolveForClaims) && SPClaimEncodingManager.IsEncodedClaim(input))
			{
				ULS.SendTraceTag(6354510u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Input is an encoded claim and DisableLegacyResolveForClaims flight is enabled so skipping legacy resolvers. FoundMatch: '{0}'.", null != sPPrincipalInfo2);
				return sPPrincipalInfo2;
			}
		}
		ICollection<SPUrlZone> collection = null;
		List<SPPrincipalResolver> list = null;
		if (web != null)
		{
			collection = web.Site.WebApplication.IisSettings.Keys;
			list = SPUserUtility.CreatePrincipalResolvers(web.Site.WebApplication, collection, web.Site.Zone, bySidResolver, web.GetSiteUserAccountDirectoryPath(), alwaysAddWindowsResolver, includeUpnInOperations: false);
		}
		else
		{
			if (webApp != null)
			{
				if (urlZone.HasValue)
				{
					collection = new List<SPUrlZone>();
					collection.Add(urlZone.Value);
				}
				else
				{
					collection = webApp.IisSettings.Keys;
				}
			}
			list = SPUserUtility.CreatePrincipalResolvers(webApp, collection, urlZone, bySidResolver, null, alwaysAddWindowsResolver, includeUpnInOperations: false);
		}
		SPPrincipalInfo sPPrincipalInfo3 = null;
		foreach (SPPrincipalResolver item in list)
		{
			try
			{
				if (item.SupportsPrincipal(scopes, sources))
				{
					sPPrincipalInfo3 = item.ResolvePrincipal(input, inputIsEmailOnly, scopes, sources, usersContainer);
				}
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(926049593u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Error in resolving user '{0}' : {1}.", input, ex3);
			}
			if (sPPrincipalInfo3 != null)
			{
				if (sPPrincipalInfo != null && StsCompareStrings(sPPrincipalInfo.LoginName, sPPrincipalInfo3.LoginName))
				{
					return sPPrincipalInfo;
				}
				return sPPrincipalInfo3;
			}
		}
		return sPPrincipalInfo;
	}

	[DirectoryServicesPermission(SecurityAction.Assert, Unrestricted = true)]
	private static SPPrincipalInfo ResolvePrincipalInternalV2(SPWeb web, SPWebApplication webApp, SPUrlZone? urlZone, string input, SPPrincipalEntityType types, SPPrincipalSource sources, SPUserCollection usersContainer, bool inputIsEmailOnly, bool alwaysAddWindowsResolver)
	{
		if (input != null)
		{
			input = input.Trim();
		}
		if (string.IsNullOrEmpty(input))
		{
			ULS.SendTraceTag(6165325u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Input is null or empty so skipping resolve.");
			return null;
		}
		bool flag = IsClaimsAuthOperation(web, webApp, types.Scopes);
		string text = null;
		SPPrincipalResolver bySidResolver = null;
		SPWebApplication sPWebApplication = webApp;
		if (sPWebApplication == null && web != null)
		{
			sPWebApplication = web.Site.WebApplication;
		}
		if (((!flag && !inputIsEmailOnly) || (flag && alwaysAddWindowsResolver)) && (sources & (SPPrincipalSource.UserInfoList | SPPrincipalSource.Windows)) != SPPrincipalSource.None && ShouldUseSidResolver(input, sPWebApplication))
		{
			try
			{
				bool flag2 = alwaysAddWindowsResolver || sPWebApplication == null;
				if (!flag2 && sPWebApplication != null)
				{
					if (web == null && urlZone.HasValue)
					{
						flag2 = webApp.IisSettings[urlZone.Value].AuthenticationMode == AuthenticationMode.Windows;
					}
					else
					{
						foreach (SPIisSettings value in sPWebApplication.IisSettings.Values)
						{
							if (value.AuthenticationMode == AuthenticationMode.Windows)
							{
								flag2 = true;
								break;
							}
						}
					}
				}
				if (flag2)
				{
					byte[] array = null;
					string domainName = null;
					string userName = null;
					SPAdvApi32.SID_NAME_USE sidUse = SPAdvApi32.SID_NAME_USE.SidTypeInvalid;
					SecurityIdentifier securityIdentifier = (SecurityIdentifier)new NTAccount(input).Translate(typeof(SecurityIdentifier));
					array = new byte[securityIdentifier.BinaryLength];
					securityIdentifier.GetBinaryForm(array, 0);
					text = PeopleEditor.GetAccountFromSid(array, out domainName, out userName, out sidUse);
					if (sidUse == SPAdvApi32.SID_NAME_USE.SidTypeWellKnownGroup && SPUserUtility.ShouldWellknownGroupBeTreatedAsUser(securityIdentifier))
					{
						sidUse = SPAdvApi32.SID_NAME_USE.SidTypeUser;
					}
					if (SPUserUtility.IsAllowedAccount(domainName, web, webApp))
					{
						bySidResolver = new SPActiveDirectoryPrincipalBySIDResolver(web, (web == null) ? webApp : web.Site.WebApplication, domainName, text, array, sidUse, bIncludeUpnInOperations: false);
					}
				}
			}
			catch (IdentityNotMappedException ex)
			{
				ULS.SendTraceTag(6165326u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Could not find idenitty for input. Input: '{0}', Exception: '{1}'.", input, ex);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(6165327u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Exception getting AD sid resolver. Input: '{0}', Exception: '{1}'.", input, ex2);
			}
		}
		SPPrincipalInfo sPPrincipalInfo = null;
		if (web != null && (sources & SPPrincipalSource.UserInfoList) != SPPrincipalSource.None)
		{
			if (IsDutyOfCarePeoplePicker())
			{
				ULS.SendTraceTag(7963031u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "ResolvePrincipalInternal2:Not resolving entities through UserInfo because of DutyOfCarePeoplePicker");
			}
			else
			{
				try
				{
					sPPrincipalInfo = SPUserUtility.ResolveAgainstUserInfoList(web, input, inputIsEmailOnly, text, types.Scopes);
				}
				catch (Exception ex3)
				{
					ULS.SendTraceTag(6165328u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Error in resolving user in userinfo list. Input: '{0}', Exception: '{1}'.", input, ex3);
				}
				if (sPPrincipalInfo == null)
				{
					ULS.SendTraceTag(6165329u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "No match in user info list. Input : {0}.", input);
				}
				else
				{
					if (sPPrincipalInfo.MatchType == MatchType.AccountName || sPPrincipalInfo.MatchType == MatchType.MobilePhone)
					{
						ULS.SendTraceTag(6165330u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Found match in user info list. Input : {0}.", input);
						return sPPrincipalInfo;
					}
					ULS.SendTraceTag(6165331u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Discarding found match in user info list because it's not on the account name or mobile phone. Input : {0}.", input);
				}
			}
		}
		if (flag)
		{
			SPPrincipalInfo sPPrincipalInfo2 = ResolvePrincipalClaimsV2(web, webApp, urlZone, input, types, sources, sPPrincipalInfo, inputIsEmailOnly);
			if (sPPrincipalInfo2 != null || !alwaysAddWindowsResolver)
			{
				return sPPrincipalInfo2;
			}
			if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.DisableLegacyResolveForClaims) && SPClaimEncodingManager.IsEncodedClaim(input))
			{
				ULS.SendTraceTag(6354511u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Input is an encoded claim and DisableLegacyResolveForClaims flight is enabled so skipping legacy resolvers. FoundMatch: '{0}'.", null != sPPrincipalInfo2);
				return sPPrincipalInfo2;
			}
		}
		ICollection<SPUrlZone> collection = null;
		List<SPPrincipalResolver> list = null;
		if (web != null)
		{
			collection = web.Site.WebApplication.IisSettings.Keys;
			list = SPUserUtility.CreatePrincipalResolvers(web.Site.WebApplication, collection, web.Site.Zone, bySidResolver, web.GetSiteUserAccountDirectoryPath(), alwaysAddWindowsResolver, includeUpnInOperations: false);
		}
		else
		{
			if (webApp != null)
			{
				if (urlZone.HasValue)
				{
					collection = new List<SPUrlZone>();
					collection.Add(urlZone.Value);
				}
				else
				{
					collection = webApp.IisSettings.Keys;
				}
			}
			list = SPUserUtility.CreatePrincipalResolvers(webApp, collection, urlZone, bySidResolver, null, alwaysAddWindowsResolver, includeUpnInOperations: false);
		}
		SPPrincipalInfo sPPrincipalInfo3 = null;
		foreach (SPPrincipalResolver item in list)
		{
			try
			{
				if (item.SupportsPrincipal(types.Scopes, sources))
				{
					sPPrincipalInfo3 = item.ResolvePrincipal(input, inputIsEmailOnly, types.Scopes, sources, usersContainer);
				}
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(6165332u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Error in resolving user '{0}' : {1}.", input, ex4);
			}
			if (sPPrincipalInfo3 != null)
			{
				if (sPPrincipalInfo != null && StsCompareStrings(sPPrincipalInfo.LoginName, sPPrincipalInfo3.LoginName))
				{
					return sPPrincipalInfo;
				}
				return sPPrincipalInfo3;
			}
		}
		return sPPrincipalInfo;
	}

	/// <param name="webApp"></param>
	/// <param name="input"></param>
	/// <param name="scopes"></param>
	/// <param name="inputIsEmailOnly"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public static SPPrincipalInfo ResolveWindowsPrincipal(SPWebApplication webApp, string input, SPPrincipalType scopes, bool inputIsEmailOnly)
	{
		return ResolveWindowsPrincipal(null, webApp, input, scopes, inputIsEmailOnly);
	}

	[DirectoryServicesPermission(SecurityAction.Assert, Unrestricted = true)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public static SPPrincipalInfo ResolveWindowsPrincipal(SPWeb web, SPWebApplication webApp, string input, SPPrincipalType scopes, bool inputIsEmailOnly)
	{
		return ResolveWindowsPrincipal(web, webApp, input, scopes, inputIsEmailOnly, includeUpnInOperations: false);
	}

	internal static SPPrincipalInfo ResolveWindowsPrincipal(SPWeb web, SPWebApplication webApp, string input, SPPrincipalType scopes, bool inputIsEmailOnly, bool includeUpnInOperations)
	{
		SPPrincipalInfo sPPrincipalInfo = null;
		if (input == null)
		{
			return null;
		}
		input = input.Trim();
		if (string.IsNullOrEmpty(input))
		{
			return null;
		}
		SPPrincipalResolver bySidResolver = null;
		SPPrincipalSource sources = SPPrincipalSource.Windows;
		if (ShouldUseSidResolver(input, webApp))
		{
			try
			{
				byte[] array = null;
				string text = null;
				string domainName = null;
				string userName = null;
				SPAdvApi32.SID_NAME_USE sidUse = SPAdvApi32.SID_NAME_USE.SidTypeInvalid;
				SecurityIdentifier securityIdentifier = (SecurityIdentifier)new NTAccount(input).Translate(typeof(SecurityIdentifier));
				array = new byte[securityIdentifier.BinaryLength];
				securityIdentifier.GetBinaryForm(array, 0);
				text = PeopleEditor.GetAccountFromSid(array, out domainName, out userName, out sidUse);
				if (sidUse == SPAdvApi32.SID_NAME_USE.SidTypeWellKnownGroup && SPUserUtility.ShouldWellknownGroupBeTreatedAsUser(securityIdentifier))
				{
					sidUse = SPAdvApi32.SID_NAME_USE.SidTypeUser;
				}
				if (SPUserUtility.IsAllowedAccount(domainName, web, webApp))
				{
					bySidResolver = new SPActiveDirectoryPrincipalBySIDResolver(web, webApp, domainName, text, array, sidUse, includeUpnInOperations);
				}
			}
			catch (Exception)
			{
			}
		}
		List<SPPrincipalResolver> list = SPUserUtility.CreatePrincipalResolvers(webApp, new List<SPUrlZone>(), null, bySidResolver, web?.GetSiteUserAccountDirectoryPath(), alwaysAddWindowsResolver: true, includeUpnInOperations);
		foreach (SPPrincipalResolver item in list)
		{
			try
			{
				if (item.SupportsPrincipal(scopes, sources))
				{
					sPPrincipalInfo = item.ResolvePrincipal(input, inputIsEmailOnly, scopes, sources, null);
				}
			}
			catch (DirectoryServicesCOMException ex2)
			{
				ULS.SendTraceTag(4756575u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Verbose, "Error in resolving user.");
				string text2 = StackTraceString(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium);
				VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
				IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.AuthZenDirectoryCOMExceptionExtendedLog, new KeyValuePair<string, string>[0]);
				if (expFeature.Enabled)
				{
					ULS.SendTraceTag(4756576u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Error in resolving user. User: '{0}', ResolverInformation: '{1}', Extended COM Exception Error Code: '{2}', Error Message: '{3}', Exception: '{4}', ExceptionStackTrace: '{5}', CurrentStack: '{6}'.", input, (item == null) ? string.Empty : item.Information, ex2.ExtendedError, ex2.ExtendedErrorMessage, ex2, ex2.StackTrace, text2 ?? string.Empty);
				}
				else
				{
					ULS.SendTraceTag(4756577u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Error in resolving user. User: '{0}', ResolverInformation: '{1}', Exception: '{2}', ExceptionStackTrace: '{3}', CurrentStack: '{4}'.", input, (item == null) ? string.Empty : item.Information, ex2, ex2.StackTrace, text2 ?? string.Empty);
				}
			}
			catch (Exception ex3)
			{
				string text3 = StackTraceString(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium);
				ULS.SendTraceTag(926251370u, ULSCat.msoulscat_WSS_Resolve, ULSTraceLevel.Medium, "Error in resolving user. User: '{0}', ResolverInformation: '{1}', Exception: '{2}', ExceptionStackTrace: '{3}', CurrentStack: '{4}'.", input, (item == null) ? string.Empty : item.Information, ex3, ex3.StackTrace, text3 ?? string.Empty);
			}
			if (sPPrincipalInfo != null)
			{
				return sPPrincipalInfo;
			}
		}
		return null;
	}

	/// <param name="web"></param>
	/// <param name="input"></param>
	/// <param name="maxCount"></param>
	/// <param name="reachedMaxCount"></param>
	[DirectoryServicesPermission(SecurityAction.Assert, Unrestricted = true)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static SPPrincipalInfo[] GetPrincipalsInGroup(SPWeb web, string input, int maxCount, out bool reachedMaxCount)
	{
		if (input == null)
		{
			throw new ArgumentNullException("input");
		}
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (!web.DoesUserHavePermissions(SPBasePermissions.BrowseUserInfo))
		{
			UnauthorizedAccessException ex = new UnauthorizedAccessException();
			SPGlobal.HandleUnauthorizedAccessException(ex);
			throw ex;
		}
		if (maxCount <= 0)
		{
			throw new ArgumentException();
		}
		reachedMaxCount = false;
		bool flag = false;
		if (web.Site == null || web.Site.WebApplication == null || web.Site.WebApplication.IisSettings == null)
		{
			throw new ArgumentNullException("web");
		}
		foreach (SPIisSettings value in web.Site.WebApplication.IisSettings.Values)
		{
			if (value.AuthenticationMode == AuthenticationMode.Windows)
			{
				flag = true;
				break;
			}
		}
		if (flag && ShouldUseSidResolver(input, web.Site.WebApplication))
		{
			try
			{
				SecurityIdentifier sid = (SecurityIdentifier)new NTAccount(input).Translate(typeof(SecurityIdentifier));
				return SPUserUtility.GetPrincipalsInSecurityGroup(web, sid, maxCount, out reachedMaxCount)?.ToArray();
			}
			catch (IdentityNotMappedException)
			{
			}
			catch (Exception)
			{
			}
		}
		int num = input.IndexOf(':');
		if (num >= 0)
		{
			string text = input.Substring(0, num);
			string text2 = input.Substring(num + 1);
			if (text2.IndexOf(':') < 0)
			{
				List<SPPrincipalInfo> list = new List<SPPrincipalInfo>();
				try
				{
					SPClaimsAuthRoleProvider sPClaimsAuthRoleProvider = null;
					if (SPClaimEncodingManager.IsEncodedClaim(input) && string.Equals(text, "c", StringComparison.OrdinalIgnoreCase) && (!Roles.Enabled || (Roles.Enabled && (sPClaimsAuthRoleProvider = Roles.Providers[text] as SPClaimsAuthRoleProvider) != null)))
					{
						if (!Roles.Enabled)
						{
							sPClaimsAuthRoleProvider = new SPClaimsAuthRoleProvider();
						}
						list.AddRange(sPClaimsAuthRoleProvider.GetUsersInRole(web, text2, maxCount, out reachedMaxCount));
					}
					else
					{
						RoleProvider roleProvider = Roles.Providers[text];
						string[] usersInRole = roleProvider.GetUsersInRole(text2);
						int num2 = 0;
						string[] array = usersInRole;
						foreach (string input2 in array)
						{
							SPPrincipalInfo item = ResolvePrincipal(web, input2, SPPrincipalType.All, SPPrincipalSource.All, null, inputIsEmailOnly: false);
							list.Add(item);
							if (++num2 >= maxCount)
							{
								reachedMaxCount = true;
								break;
							}
						}
					}
					return list.ToArray();
				}
				catch (NotImplementedException)
				{
				}
				catch (NotSupportedException)
				{
				}
			}
		}
		foreach (SPGroup siteGroup in web.SiteGroups)
		{
			if (string.Compare(siteGroup.Name, input, ignoreCase: true, CultureInfo.InvariantCulture) == 0)
			{
				return SPUserUtility.GetPrincipalsInLocalGroup(web, siteGroup, maxCount, out reachedMaxCount).ToArray();
			}
		}
		return null;
	}

	[ClientCallableMethod(Name = "ExpandGroupsToPrincipals", OperationType = OperationType.Default, ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	internal static SPPrincipalInfo[] ExpandGroupsToPrincipalsUsingCurrentContext(string[] inputs, int maxCount)
	{
		SPWeb web = SPContext.Current.Web;
		if (web == null)
		{
			throw new SPException(SPResource.GetString("ContextWebNotFound"));
		}
		if (inputs == null)
		{
			throw GetStandardArgumentNullException("inputs");
		}
		if (maxCount <= 0)
		{
			throw GetStandardArgumentException("maxCount");
		}
		Queue<SPPrincipalInfo> searchInputs = NormalizeUserInputsToPrincipals(web, inputs);
		Dictionary<string, SPPrincipalInfo> dictionary = new Dictionary<string, SPPrincipalInfo>();
		bool reachedMaxCount = false;
		while (searchInputs.Count > 0 && dictionary.Count < maxCount)
		{
			SPPrincipalInfo sPPrincipalInfo = searchInputs.Dequeue();
			if (sPPrincipalInfo.PrincipalType == SPPrincipalType.SharePointGroup || sPPrincipalInfo.PrincipalType == SPPrincipalType.SecurityGroup || sPPrincipalInfo.PrincipalType == SPPrincipalType.DistributionList)
			{
				SPPrincipalInfo[] array = null;
				int maxCount2 = maxCount - dictionary.Count + 1;
				if (sPPrincipalInfo.PrincipalType == SPPrincipalType.SharePointGroup)
				{
					List<SPPrincipalInfo> list = null;
					try
					{
						list = SPUserUtility.GetPrincipalsInLocalGroup(web, web.SiteGroups.GetByIDNoThrow(sPPrincipalInfo.PrincipalId), maxCount2, out reachedMaxCount);
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(6403205u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Failed to get results from GetPrincipalsInLocalGroup. LoginName: {0}, PrincipalId: {1}, Exception: {2}", sPPrincipalInfo.LoginName, sPPrincipalInfo.PrincipalId, ex.ToString());
					}
					if (list != null && list.Count > 0)
					{
						array = list.ToArray();
					}
				}
				else
				{
					try
					{
						array = GetPrincipalsInGroup(web, sPPrincipalInfo.LoginName, maxCount2, out reachedMaxCount);
					}
					catch (Exception ex2)
					{
						ULS.SendTraceTag(6403206u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Failed to get results from GetPrincipalsInGroup. LoginName: {0}, Exception: {1}", sPPrincipalInfo.LoginName, ex2.ToString());
					}
				}
				if (reachedMaxCount)
				{
					break;
				}
				if (array != null && array.Length > 0)
				{
					Array.ForEach(array, delegate(SPPrincipalInfo principal)
					{
						searchInputs.Enqueue(principal);
					});
				}
				else
				{
					dictionary[sPPrincipalInfo.LoginName] = sPPrincipalInfo;
				}
			}
			else
			{
				dictionary[sPPrincipalInfo.LoginName] = sPPrincipalInfo;
			}
		}
		if (reachedMaxCount || searchInputs.Count > 0)
		{
			ULS.SendTraceTag(6403207u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Number of expanded users by ExpandGroupsToPrincipals exceeded maximum count. inputs: {0}, maxCount: {1}", string.Join(";#", inputs), maxCount);
			ClientServiceException ex3 = new ClientServiceException(SPResource.GetString("NumberOfExpandedUsersInGroupsLimitExceeded"));
			ex3.ErrorInformation = new ErrorInformation
			{
				HttpStatusCode = HttpStatusCode.BadRequest
			};
			throw new SPException(SPResource.GetString("NumberOfExpandedUsersInGroupsLimitExceeded"), ex3);
		}
		return dictionary.Values.ToArray();
	}

	private static Queue<SPPrincipalInfo> NormalizeUserInputsToPrincipals(SPWeb web, string[] inputs)
	{
		if (web == null)
		{
			throw new SPException(SPResource.GetString("ContextWebNotFound"));
		}
		if (inputs == null)
		{
			throw GetStandardArgumentNullException("inputs");
		}
		Queue<SPPrincipalInfo> queue = new Queue<SPPrincipalInfo>();
		foreach (string text in inputs)
		{
			int result = -1;
			SPPrincipalInfo sPPrincipalInfo = null;
			if (int.TryParse(text, out result) && result > 0)
			{
				SPPrincipal sPPrincipal = (SPPrincipal)(((object)web.SiteGroups.GetByIDNoThrow(result)) ?? ((object)web.SiteUsers.GetByIDNoThrow(result)));
				if (sPPrincipal != null && (sPPrincipalInfo = ResolvePrincipal(web, sPPrincipal.LoginName, sPPrincipal.PrincipalType, SPPrincipalSource.UserInfoList, null, inputIsEmailOnly: false)) != null)
				{
					queue.Enqueue(sPPrincipalInfo);
					continue;
				}
				ULS.SendTraceTag(6403208u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Failed to resolve principal info. Input: {0}", text);
			}
			else
			{
				sPPrincipalInfo = ResolvePrincipal(web, text, SPPrincipalType.All, SPPrincipalSource.All, null, inputIsEmailOnly: false);
				if (sPPrincipalInfo != null)
				{
					queue.Enqueue(sPPrincipalInfo);
					continue;
				}
				ULS.SendTraceTag(6403209u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Failed to get result from ResolvePrincipal. Input: {0}", text);
			}
		}
		return queue;
	}

	internal static bool ShouldUseSidResolver(string input, SPWebApplication webApp)
	{
		if (input == null || input.IndexOf('\\') <= 0)
		{
			if (webApp != null)
			{
				return !webApp.PeoplePickerSettings.ActiveDirectoryRestrictIsolatedNameLevel;
			}
			return false;
		}
		return true;
	}

	internal static string TryGetNT4StyleAccountName(string input)
	{
		return TryGetNT4StyleAccountName(input, null);
	}

	internal static string TryGetNT4StyleAccountName(string input, SPWebApplication webApp)
	{
		if (string.IsNullOrEmpty(input) || input.IndexOf(':') >= 0 || input.IndexOf('\\') >= 0)
		{
			return input;
		}
		try
		{
			bool flag = false;
			if (webApp == null)
			{
				flag = true;
			}
			else
			{
				foreach (SPIisSettings value in webApp.IisSettings.Values)
				{
					if (value.AuthenticationMode == AuthenticationMode.Windows)
					{
						flag = true;
						break;
					}
				}
			}
			if (flag)
			{
				string text = null;
				string domainName = null;
				string userName = null;
				SPAdvApi32.SID_NAME_USE sidUse = SPAdvApi32.SID_NAME_USE.SidTypeInvalid;
				SecurityIdentifier securityIdentifier = (SecurityIdentifier)new NTAccount(input).Translate(typeof(SecurityIdentifier));
				byte[] array = new byte[securityIdentifier.BinaryLength];
				securityIdentifier.GetBinaryForm(array, 0);
				return PeopleEditor.GetAccountFromSid(array, out domainName, out userName, out sidUse);
			}
		}
		catch (Exception)
		{
		}
		return input;
	}

	internal static IDictionary<int, SPPrincipalInfo> GetPrincipalInfoByIds(SPWeb web, IList<int> ids)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (!web.DoesUserHavePermissions(SPBasePermissions.BrowseUserInfo))
		{
			UnauthorizedAccessException ex = new UnauthorizedAccessException();
			SPGlobal.HandleUnauthorizedAccessException(ex);
			throw ex;
		}
		return SPUserUtility.GetPrincipalInfoByIds(web, ids, includeDeleted: false);
	}

	/// <summary>Returns the set of accept headers associated with file extensions defined in the configuration file for a site.</summary>
	/// <returns>A string array that contains the accept headers for the site. </returns>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static string[] GetAcceptHeaderExtensions(SPWeb web)
	{
		if (web == null || web.Request == null)
		{
			throw new ArgumentNullException("web");
		}
		return web.Request.GetAcceptHeaderExtensionsAsStringList(web.Site.CompatibilityLevel).ToUpper().Split(' ');
	}

	/// <summary>Returns the Universal Resource Locator (URL) of a back-end converter program that is used to handle a request when the client computer does not have the Microsoft Office application installed.</summary>
	/// <param name="web">A Microsoft.SharePoint.SPWeb object that represents the parent Web site for the file.</param>
	/// <param name="strExtension">A string that contains the file name extension of the file that is converted.</param>
	/// <param name="strHandlerUrl">A string that contains the URL of the converter program.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void GetHtmlTranslateUrlFromExt(SPWeb web, string strExtension, out string strHandlerUrl)
	{
		if (web == null || web.Request == null)
		{
			throw new ArgumentNullException("web");
		}
		web.Request.GetHtmlTrUrlFromExt(strExtension, web.Site.CompatibilityLevel, out strHandlerUrl);
	}

	/// <summary>Returns a Boolean value that specifies whether an e-mail server has been set for the site.</summary>
	/// <returns>If true, the e-mail server has been set; otherwise false. </returns>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</param>
	[ClientCallable]
	public static bool IsEmailServerSet(SPWeb web)
	{
		if (web == null || web.Site == null || web.Site.WebApplication == null)
		{
			throw new ArgumentNullException("web");
		}
		return web.Site.WebApplication.IsEmailServerSet;
	}

	internal static void LoadDataTable(Type columns, ref object[,] objRawData, out DataTable dataTable)
	{
		dataTable = new DataTable();
		string[] names = Enum.GetNames(columns);
		int num = 0;
		string[] array = names;
		foreach (string columnName in array)
		{
			dataTable.Columns.Add(columnName, objRawData[num, 0].GetType());
			num++;
		}
		for (int j = 0; j <= objRawData.GetUpperBound(1); j++)
		{
			ArrayList arrayList = new ArrayList();
			for (int k = 0; k <= objRawData.GetUpperBound(0); k++)
			{
				arrayList.Add(objRawData[k, j]);
			}
			dataTable.Rows.Add(arrayList.ToArray());
		}
	}

	internal static void LoadDataTable(ref object[,] objRawData, ref DataTable dataTable, int maxRows)
	{
		if (maxRows < 0 || maxRows > objRawData.GetUpperBound(1) + 1)
		{
			maxRows = objRawData.GetUpperBound(1) + 1;
		}
		for (int i = 0; i < maxRows; i++)
		{
			ArrayList arrayList = new ArrayList();
			for (int j = 0; j <= objRawData.GetUpperBound(0); j++)
			{
				arrayList.Add(objRawData[j, i]);
			}
			dataTable.Rows.Add(arrayList.ToArray());
		}
	}

	/// <summary>Returns the difference between two specified DateTime values as a string.</summary>
	/// <returns>A string that contains the difference between the two times. </returns>
	/// <param name="dtEarlierTime">A System.DateTime object that contains the earlier date and time.</param>
	/// <param name="dtLaterTime">A System.DateTime object that contains the later date and time.</param>
	public static string TimeDeltaAsString(DateTime dtEarlierTime, DateTime dtLaterTime)
	{
		int num = Convert.ToInt32(Math.Round((dtLaterTime - dtEarlierTime).TotalMinutes));
		if (num >= 0)
		{
			if (num < 90)
			{
				if (num > 1)
				{
					return SPResource.GetString("MinutesAgo", Convert.ToString(num));
				}
				return SPResource.GetString("MinuteAgo");
			}
			if (num < 2160)
			{
				return SPResource.GetString("HoursAgo", Convert.ToString(Convert.ToInt32(Math.Round((double)num / 60.0))));
			}
			if (num < 15840)
			{
				return SPResource.GetString("DaysAgo", Convert.ToString(Convert.ToInt32(Math.Round((double)num / 1440.0))));
			}
			if (num < 70560)
			{
				return SPResource.GetString("WeeksAgo", Convert.ToString(Convert.ToInt32(Math.Round((double)num / 10080.0))));
			}
			if (num < 788940)
			{
				return SPResource.GetString("MonthsAgo", Convert.ToString(Convert.ToInt32(Math.Round((double)num / 43200.0))));
			}
			return SPResource.GetString("YearsAgo", Convert.ToString(Convert.ToInt32(Math.Round((double)num / 525960.0))));
		}
		return SPResource.GetString("NoDate");
	}

	/// <param name="web"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static object GetWebContentIndexingTimestamps(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return web.GetWebContentIndexingTimestamps();
	}

	public static string GetIncorrectUIVersionMessage(bool needNewUIVersion)
	{
		if (needNewUIVersion)
		{
			return SPResource.GetString("NeedsNewUIVersion");
		}
		return SPResource.GetString("NeedsOldUIVersion");
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool IsDesignTimeRender()
	{
		HttpContext current = HttpContext.Current;
		if (current == null)
		{
			throw new InvalidOperationException();
		}
		if (SPContext.Current != null)
		{
			return SPContext.Current.IsDesignTime;
		}
		object obj = current.Items["designRender"];
		if (obj != null)
		{
			return (bool)obj;
		}
		return false;
	}

	internal static void GetIconAndControl(SPWeb web, string strFileName, string strProgID, IconSize size, out string strIconUrl, out string strOpenControl)
	{
		GetIconAndControl(web, strFileName, strProgID, size, out strIconUrl, out strOpenControl, out var _);
	}

	internal static void GetIconAndControl(SPWeb web, string strFileName, string strProgID, IconSize size, out string strIconUrl, out string strOpenControl, out string strOpenApp)
	{
		if (string.IsNullOrEmpty(strFileName))
		{
			strIconUrl = string.Empty;
			strOpenControl = string.Empty;
			strOpenApp = string.Empty;
			return;
		}
		string text = strFileName;
		int num = text.LastIndexOf('.');
		if (num != -1)
		{
			text = text.Substring(num + 1);
		}
		web.Request.GetIcon(strProgID, text, web.Site.CompatibilityLevel, out strIconUrl, out strOpenControl);
		switch (size)
		{
		case IconSize.Size32:
			strIconUrl = "lg_" + strIconUrl;
			break;
		case IconSize.Size256:
			strIconUrl = "256_" + strIconUrl;
			break;
		}
		DdwRuntime ddwRuntime = new DdwRuntime();
		ddwRuntime.Wp = new DataFormWebPart();
		strOpenApp = ddwRuntime.MapToApp(strProgID, text);
	}

	internal static string HtmlTransProgIdFromFileName(string attachmentFileName)
	{
		if (!string.IsNullOrEmpty(attachmentFileName))
		{
			int num = attachmentFileName.LastIndexOf(".", StringComparison.OrdinalIgnoreCase);
			if (num != -1)
			{
				string text = attachmentFileName.Substring(num + 1);
				if (!string.IsNullOrEmpty(text))
				{
					return HtmlTransProgID(text);
				}
			}
		}
		return string.Empty;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static string HtmlTransProgID(string szExt)
	{
		try
		{
			string text = HtmlProgMap[szExt];
			if (!string.IsNullOrEmpty(text))
			{
				return text;
			}
		}
		catch (Exception)
		{
		}
		return string.Empty;
	}

	internal static string HtmlTransHandleUrl(string szExt)
	{
		try
		{
			string value = HandleUrlMap[szExt];
			if (!string.IsNullOrEmpty(value))
			{
				return "TRUE";
			}
		}
		catch (Exception)
		{
		}
		return "FALSE";
	}

	private static void InitializeHtmlTransinfo()
	{
		try
		{
			XmlTextReader xmlTextReader = new XmlTextReader(new StreamReader(HtmlTransinfoPath));
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			_htmlProgMap = new NameValueCollection();
			_handleUrlMap = new NameValueCollection();
			while (xmlTextReader.Read())
			{
				if (!(xmlTextReader.LocalName == "Mapping"))
				{
					continue;
				}
				string text = null;
				string value = null;
				string value2 = null;
				if (xmlTextReader.MoveToAttribute("Extension"))
				{
					text = xmlTextReader.Value;
				}
				if (xmlTextReader.MoveToAttribute("HandlerUrl"))
				{
					value = xmlTextReader.Value;
				}
				if (xmlTextReader.MoveToAttribute("ProgId"))
				{
					value2 = xmlTextReader.Value;
				}
				if (!string.IsNullOrEmpty(text))
				{
					if (!string.IsNullOrEmpty(value2))
					{
						_htmlProgMap[text] = value2;
					}
					if (!string.IsNullOrEmpty(value))
					{
						_handleUrlMap[text] = value;
					}
				}
			}
		}
		catch (Exception)
		{
		}
	}

	/// <summary>Returns the name of the image file for the icon that is used to represent the specified file.</summary>
	/// <returns>A string that contains the name of the image file for the icon. </returns>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site containing the file.</param>
	/// <param name="strFileName">A string that contains the file name.</param>
	/// <param name="strProgID">A string that contains the ProgID of the application that was used to create the file.</param>
	public static string MapToIcon(SPWeb web, string strFileName, string strProgID)
	{
		GetIconAndControl(web, strFileName, strProgID, IconSize.Size16, out var strIconUrl, out var _);
		return strIconUrl;
	}

	public static string MapToIcon(SPWeb web, string strFileName, string strProgID, IconSize size)
	{
		GetIconAndControl(web, strFileName, strProgID, size, out var strIconUrl, out var _);
		return strIconUrl;
	}

	/// <param name="web"></param>
	/// <param name="strFileName"></param>
	/// <param name="strProgID"></param>
	public static string MapToControl(SPWeb web, string strFileName, string strProgID)
	{
		GetIconAndControl(web, strFileName, strProgID, IconSize.Size16, out var _, out var strOpenControl);
		return strOpenControl;
	}

	public static string MapToApp(SPWeb web, string strFileName, string strProgID)
	{
		GetIconAndControl(web, strFileName, strProgID, IconSize.Size16, out var _, out var _, out var strOpenApp);
		return strOpenApp;
	}

	/// <param name="web"></param>
	/// <param name="strFileName"></param>
	/// <param name="strProgId"></param>
	public static string MapToServerFileRedirect(SPWeb web, string strFileName, string strProgId)
	{
		return MapToServerFileRedirect(web, strFileName, strProgId, null, bForHtmlRender: false, -1);
	}

	public static string GetServerFileRedirectForLinking(SPWeb web, string strFileName, string strProgId)
	{
		string text = MapToServerFileRedirect(web, strFileName, strProgId, null, bForHtmlRender: false, -1);
		if ((!DurableLinksEnabled() || web.Site.CompatibilityLevel < 15) && !string.IsNullOrEmpty(text))
		{
			int num = strFileName.IndexOf("?", StringComparison.Ordinal);
			if (num != -1)
			{
				return text;
			}
			num = strFileName.IndexOf("://", StringComparison.Ordinal);
			text = ((num == -1) ? (web.Site.MakeFullUrl(strFileName) + "?Web=1") : (strFileName + "?Web=1"));
		}
		return text;
	}

	internal static string GetServerFileRedirectForLinking2(SPWeb web, string strFileName, string strHTMLFileType, string strProgId, Guid uniqueId, bool bForHtmlRender)
	{
		string text = MapToServerFileRedirect(web, strFileName, strHTMLFileType, uniqueId, bForHtmlRender, -1);
		if (strHTMLFileType == null)
		{
			strHTMLFileType = string.Empty;
		}
		if (strProgId == null)
		{
			strProgId = string.Empty;
		}
		if (!string.IsNullOrEmpty(text) && strHTMLFileType == strProgId && text.IndexOf("/FormServer.aspx?", StringComparison.OrdinalIgnoreCase) == -1)
		{
			int num = strFileName.IndexOf("?", StringComparison.Ordinal);
			if (num != -1)
			{
				return text;
			}
			num = strFileName.IndexOf("://", StringComparison.Ordinal);
			text = ((num == -1) ? (web.Site.MakeFullUrl(strFileName) + "?d=w" + uniqueId.ToString("N")) : (strFileName + "?d=w" + uniqueId.ToString("N")));
			if (bForHtmlRender)
			{
				text = "1" + text;
			}
		}
		return text;
	}

	internal static Guid GetUniqueIdFromLinkingUrl(string strLinkingUrl)
	{
		NameValueCollection paramsFromUrlString = GetParamsFromUrlString(strLinkingUrl);
		if (paramsFromUrlString == null)
		{
			return Guid.Empty;
		}
		string text = paramsFromUrlString["d"];
		if (!string.IsNullOrEmpty(text) && text.Length == 33 && text.Substring(0, 1).ToLowerInvariant() == "w" && TryParseGuid(text.Substring(1), out var guid))
		{
			return guid;
		}
		return Guid.Empty;
	}

	public static string MapToServerFileRedirect(SPWeb web, string strFileName, string strProgId, int redirect)
	{
		return MapToServerFileRedirect(web, strFileName, strProgId, null, bForHtmlRender: false, redirect);
	}

	internal static string MapToServerFileRedirect(SPWeb web, string strFileName, string strProgId, Guid? uniqueId, bool bForHtmlRender, int redirect)
	{
		if (web == null || web.Request == null)
		{
			throw new ArgumentNullException("web");
		}
		Guid gDocId = Guid.Empty;
		if (uniqueId.HasValue)
		{
			gDocId = uniqueId.Value;
		}
		web.Request.GetServerFileRedirect(ContextCompatibilityLevel, strProgId, strFileName, web.Url, bForHtmlRender, redirect, web.Site.WebApplication.UseClaimsAuthentication, gDocId, out var pbstrServerFileRedirect);
		return pbstrServerFileRedirect;
	}

	public static string MapToServerFileRedirect(string webUrl, int compatibilityLevel, string strFileName, string strProgId, Guid? uniqueId, bool bForHtmlRender, int redirect)
	{
		if (SPContext.Current == null || SPContext.Current.Web == null)
		{
			throw new InvalidOperationException(SPResource.GetString("MapToServerFileRedirectMissingContextExceptionMessage"));
		}
		SPWeb web = SPContext.Current.Web;
		if (web.Request == null)
		{
			throw new InvalidOperationException(SPResource.GetString("MapToServerFileRedirectMissingSPRequestExceptionMessage"));
		}
		Guid gDocId = Guid.Empty;
		if (uniqueId.HasValue)
		{
			gDocId = uniqueId.Value;
		}
		web.Request.GetServerFileRedirect(compatibilityLevel, strProgId, strFileName, webUrl, bForHtmlRender, redirect, web.Site.WebApplication.UseClaimsAuthentication, gDocId, out var pbstrServerFileRedirect);
		return pbstrServerFileRedirect;
	}

	internal static bool DurableLinksEnabled()
	{
		bool result = true;
		if (SPContext.Current != null)
		{
			result = !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DisableDurableLinks);
		}
		return result;
	}

	internal static bool ImprovedDurableLinksEnabled()
	{
		bool result = true;
		if (SPFarm.CheckFlag(ServerDebugFlags.EnableImprovedDurableLinks))
		{
			return true;
		}
		if (SPContext.Current != null)
		{
			result = VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.ImprovedDurableLinks);
		}
		return result;
	}

	internal static bool RenameExistingItemsOnRecycleEnabled()
	{
		bool result = false;
		if (SPContext.Current != null)
		{
			result = VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.RenameExistingItemsOnRecycle);
		}
		if (SPFarm.CheckFlag(ServerDebugFlags.DisableRenameExistingItemsOnRecycle))
		{
			result = false;
		}
		else if (SPFarm.CheckFlag(ServerDebugFlags.EnableRenameExistingItemsOnRecycle))
		{
			result = true;
		}
		return result;
	}

	internal static bool RemoveIETrustZoneEnabled(SPList list)
	{
		bool result = false;
		if (SPContext.Current != null && list != null)
		{
			result = VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.RemoveIETrustZone) && list.BaseType == SPBaseType.DocumentLibrary && list.BaseTemplate != SPListTemplateType.WebPageLibrary;
		}
		return result;
	}

	internal static bool Block14ModeSite()
	{
		return VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.Block14ModeSite);
	}

	/// <param name="web"></param>
	public static Pair MapWebToIcon(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return MapWebToIcon(web.WebTemplateId, web.Configuration, web.MeetingCount);
	}

	internal static Pair MapWebToIcon(int templateId, short provisionConfig, int meetingCount)
	{
		bool flag = templateId == 1 && provisionConfig == 2;
		string x;
		string y;
		if (templateId == 2)
		{
			if (meetingCount == -1)
			{
				x = "recurmtg.gif";
				y = SPResource.GetString("RecurringMeetingTooltip");
			}
			else if (meetingCount > 1)
			{
				x = "mtgicon.gif";
				y = SPResource.GetString("MultipleMeetingTooltip");
			}
			else if (meetingCount == 1)
			{
				x = "mtgicon.gif";
				y = SPResource.GetString("SingleMeetingTooltip");
			}
			else
			{
				x = "mtgicon.gif";
				y = SPResource.GetString("EmptyMeetingTooltip");
			}
		}
		else if (flag)
		{
			x = "istdw.png";
			y = SPResource.GetString("DWSTooltip");
		}
		else
		{
			x = "SharePointFoundation16.png";
			y = SPResource.GetString("STSTooltip");
		}
		return new Pair(x, y);
	}

	internal static bool ProcessAttachmentUpload(SPList list, SPListItem listItem, HttpFileCollection uploadedFiles, string attachmentIDs)
	{
		bool flag = false;
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(SPResource.GetString("AttachmentFileFailedPrologue"));
		bool result = false;
		if (uploadedFiles.Count > 0)
		{
			for (int i = 0; i < uploadedFiles.Count; i++)
			{
				HttpPostedFile httpPostedFile = uploadedFiles[i];
				if (string.IsNullOrEmpty(httpPostedFile.FileName))
				{
					continue;
				}
				if (httpPostedFile.ContentLength <= 0)
				{
					flag = true;
					stringBuilder.Append(SPResource.GetString("AttachmentFileNotFound", httpPostedFile.FileName));
					continue;
				}
				int num = httpPostedFile.FileName.LastIndexOf('.') + 1;
				if (num > 0 && num < httpPostedFile.FileName.Length)
				{
					string item = httpPostedFile.FileName.Substring(num);
					if (list.ParentWeb.Site.WebApplication.BlockedFileExtensions.Contains(item))
					{
						flag = true;
						stringBuilder.Append(SPResource.GetString("AttachmentFileBlocked", httpPostedFile.FileName));
						continue;
					}
				}
				byte[] array = new byte[httpPostedFile.ContentLength];
				int num2 = httpPostedFile.InputStream.Read(array, 0, httpPostedFile.ContentLength);
				if (num2 != httpPostedFile.ContentLength)
				{
					flag = true;
					stringBuilder.Append(SPResource.GetString("CouldNotUploadFile", httpPostedFile.FileName));
				}
				else
				{
					listItem.Attachments.Add(httpPostedFile.FileName, array);
					result = true;
				}
			}
		}
		if (attachmentIDs != null && attachmentIDs.Length > 0)
		{
			char[] separator = new char[1] { ';' };
			string[] array2 = attachmentIDs.Split(separator);
			for (int j = 0; j < array2.Length; j++)
			{
				if (array2[j].Length != 0)
				{
					if (list.ParentWeb.Site.WebApplication.RecycleBinEnabled)
					{
						listItem.Attachments.Recycle(new Guid(array2[j]));
					}
					else
					{
						listItem.Attachments.Delete(new Guid(array2[j]));
					}
					result = true;
				}
			}
		}
		if (flag)
		{
			throw new InvalidOperationException(stringBuilder.ToString());
		}
		return result;
	}

	internal static string GetImnPawnHtml(string sip, string email)
	{
		string localizedString = GetLocalizedString("$Resources:core,userinfo_schema_nopresenceinfo;", "core", (uint)Thread.CurrentThread.CurrentUICulture.LCID);
		return GetImnPawnHtml(sip, email, localizedString, SPFieldUser.UserPictureSize.None, fHideImage: false);
	}

	internal static string GetImnPawnHtml(string sip, string email, string alt, SPFieldUser.UserPictureSize picSize, bool fHideImage)
	{
		bool isCompatibilityLevel15Up = IsCompatibilityLevel15Up;
		string imageUrlWithRevision = GetImageUrlWithRevision("/" + SPUrlUtility.CombineUrl(ContextLayoutsFolder, "images/spimn.png"));
		string imageUrlWithRevision2 = GetImageUrlWithRevision("/" + SPUrlUtility.CombineUrl(ContextLayoutsFolder, "images/blank.gif"));
		string text = imageUrlWithRevision2;
		string text2 = string.Empty;
		string text3 = string.Empty;
		string text4 = string.Empty;
		string text5 = string.Empty;
		string text6 = string.Empty;
		string text7 = "ms-spimn-img";
		string text8 = "ms-spimn-presenceWrapper";
		string text9 = "ms-imnlink";
		int num = Interlocked.Increment(ref s_ImnId);
		int num2 = 0;
		int num3 = 0;
		if (fHideImage)
		{
			text7 = "ms-hide";
			text3 = "tabIndex='-1'";
		}
		else
		{
			if (picSize != SPFieldUser.UserPictureSize.None)
			{
				num2 = (int)picSize;
				num3 = ((picSize != SPFieldUser.UserPictureSize.Size_72px) ? 5 : 8);
			}
			else
			{
				num2 = (isCompatibilityLevel15Up ? 10 : 12);
				num3 = num2;
				text8 += (isCompatibilityLevel15Up ? " ms-imnImg" : "");
			}
			if (isCompatibilityLevel15Up)
			{
				text7 += string.Format(CultureInfo.CurrentUICulture, " ms-spimn-presence-disconnected-{0}x{1}x32", new object[2] { num3, num2 });
				text8 += string.Format(CultureInfo.CurrentUICulture, " ms-spimn-imgSize-{0}x{1}", new object[2] { num3, num2 });
				text4 = string.Format(CultureInfo.CurrentUICulture, "<span class='{0}'>", new object[1] { text8 });
				text5 = "<span class='ms-imnSpan'>";
				text6 = "</span>";
				text9 += " ms-spimn-presenceLink";
				text = imageUrlWithRevision;
			}
			else
			{
				text2 = "style='border:none; height:" + num2 + "px; width: " + num3 + "px'";
			}
		}
		if (string.IsNullOrEmpty(sip))
		{
			if (string.IsNullOrEmpty(email))
			{
				return string.Format(CultureInfo.CurrentUICulture, "<span class='ms-spimn-presenceLink'>{0}<img class='{1}' src='{2}' {3} alt='' />{4}</span>", text4, text7, text, text2, text6);
			}
			StringBuilder stringBuilder = new StringBuilder(512);
			stringBuilder.Append(string.Format(CultureInfo.CurrentUICulture, ImnPawnHtml, text5, text9, text3, text4, text7, text, text2));
			stringBuilder.Append(alt);
			stringBuilder.Append("' sip='");
			stringBuilder.Append(SPHttpUtility.HtmlEncode(email));
			stringBuilder.Append("' id='imn_");
			stringBuilder.Append(num.ToString(CultureInfo.InvariantCulture));
			stringBuilder.Append(",type=smtp'/>");
			stringBuilder.Append(text6);
			stringBuilder.Append("</a>");
			stringBuilder.Append(text6);
			return stringBuilder.ToString();
		}
		StringBuilder stringBuilder2 = new StringBuilder(512);
		stringBuilder2.Append(string.Format(CultureInfo.CurrentUICulture, ImnPawnHtml, text5, text9, text3, text4, text7, text, text2));
		stringBuilder2.Append(alt);
		stringBuilder2.Append("' sip='");
		stringBuilder2.Append(SPHttpUtility.HtmlEncode(sip));
		stringBuilder2.Append("' id='imn_");
		stringBuilder2.Append(num.ToString(CultureInfo.InvariantCulture));
		stringBuilder2.Append(",type=sip'/>");
		stringBuilder2.Append(text6);
		stringBuilder2.Append("</a>");
		stringBuilder2.Append(text6);
		return stringBuilder2.ToString();
	}

	internal static string GetEmptyImnPawnHtml()
	{
		return GetImnPawnHtml(null, null, null, SPFieldUser.UserPictureSize.None, fHideImage: false);
	}

	internal static object[,] ArrayFromHashtable(Hashtable hashtable)
	{
		if (hashtable == null)
		{
			return null;
		}
		int num = 0;
		object[,] array = new object[2, hashtable.Count];
		IDictionaryEnumerator enumerator = hashtable.GetEnumerator();
		while (enumerator.MoveNext())
		{
			array[0, num] = enumerator.Key;
			array[1, num] = enumerator.Value;
			num++;
		}
		return array;
	}

	internal static Hashtable HashtableFromArray(object o)
	{
		Hashtable hashtable = new Hashtable();
		if (o != null && o.GetType().IsArray && 2 == ((Array)o).Rank)
		{
			object[,] array = (object[,])o;
			int upperBound = array.GetUpperBound(1);
			for (int i = 0; i <= upperBound; i++)
			{
				object obj = array[0, i];
				if (obj == null || !(obj.GetType() == typeof(string)))
				{
					continue;
				}
				object obj2 = array[1, i];
				if (obj2 != null && obj2.GetType() == typeof(ulong))
				{
					long num = (long)(ulong)obj2;
					if (num < 599266080000000000L)
					{
						num = 599266080000000000L;
					}
					obj2 = new DateTime(num);
				}
				hashtable[obj] = obj2;
			}
		}
		return hashtable;
	}

	internal static StringDictionary StringDictionaryFromArray(object o)
	{
		StringDictionary stringDictionary = new StringDictionary();
		if (o != null && o.GetType().IsArray && 2 == ((Array)o).Rank)
		{
			object[,] array = (object[,])o;
			int upperBound = array.GetUpperBound(1);
			for (int i = 0; i <= upperBound; i++)
			{
				object obj = array[0, i];
				if (obj != null && obj.GetType() == typeof(string))
				{
					object obj2 = array[1, i];
					string key = (string)obj;
					string value = (string)obj2;
					stringDictionary[key] = value;
				}
			}
		}
		return stringDictionary;
	}

	internal static void UpdateArrayFromHashtable(ref object o, Hashtable ht)
	{
		if (ht == null)
		{
			return;
		}
		Hashtable hashtable = new Hashtable();
		int num = 0;
		object[,] array;
		int num2;
		if (o == null)
		{
			array = null;
			num2 = -1;
		}
		else
		{
			if (!o.GetType().IsArray || 2 != ((Array)o).Rank)
			{
				return;
			}
			array = (object[,])o;
			num2 = array.GetUpperBound(1);
		}
		for (int i = 0; i <= num2; i++)
		{
			object obj = array[0, i];
			if (obj != null && obj.GetType() == typeof(string))
			{
				hashtable.Add(obj, i);
				if (!ht.ContainsKey(obj))
				{
					num++;
				}
			}
		}
		object[,] array2 = new object[3, ht.Count + num];
		int num3 = 0;
		IDictionaryEnumerator enumerator = ht.GetEnumerator();
		while (enumerator.MoveNext())
		{
			if (enumerator.Key.GetType() != typeof(string))
			{
				throw new SPInvalidPropertyException(SPResource.GetString("InvalidPropertyNameType"), enumerator.Key.ToString());
			}
			string text = (string)enumerator.Key;
			if (string.IsNullOrEmpty(text) || text[0] == ' ' || text[0] == '\t')
			{
				throw new SPInvalidPropertyException(SPResource.GetString("InvalidPropertyName"), text);
			}
			int num4;
			if (!hashtable.ContainsKey(text))
			{
				num4 = ((enumerator.Value != null && enumerator.Value is string) ? 1 : 0);
			}
			else
			{
				num4 = (int)array[2, (int)hashtable[text]];
				if (num4 == 0 && enumerator.Value != null && enumerator.Value is string)
				{
					num4 = 1;
				}
				hashtable.Remove(text);
			}
			object obj2 = enumerator.Value;
			if (obj2 != null)
			{
				Type type = obj2.GetType();
				if (type == typeof(DateTime))
				{
					long ticks = ((DateTime)obj2).Ticks;
					if (ticks < 599266080000000000L)
					{
						throw new SPInvalidPropertyException(SPResource.GetString("InvalidTimePropertyValue"), text);
					}
					obj2 = (ulong)ticks;
				}
				else if (type != typeof(string) && type != typeof(int) && type != typeof(bool))
				{
					throw new SPInvalidPropertyException(SPResource.GetString("InvalidPropertyValue"), text);
				}
				if (type == typeof(bool) && (num4 == 5 || num4 == 0))
				{
					obj2 = obj2.ToString().ToUpperInvariant();
				}
				if (num4 > 0 && num4 < ObjectType.Length && ObjectType[num4] != type)
				{
					if (type == typeof(string) && ObjectType[num4] == typeof(int) && int.TryParse(obj2.ToString(), out var result))
					{
						obj2 = result;
						type = ObjectType[num4];
					}
					else
					{
						if (!(type == typeof(int)) || !(ObjectType[num4] == typeof(string)))
						{
							throw new SPInvalidPropertyException(SPResource.GetString("InvalidPropertyType", text), text);
						}
						obj2 = obj2.ToString();
						type = ObjectType[num4];
					}
				}
			}
			array2[0, num3] = text;
			array2[1, num3] = obj2;
			array2[2, num3] = num4;
			num3++;
		}
		enumerator = hashtable.GetEnumerator();
		while (enumerator.MoveNext())
		{
			array2[0, num3] = enumerator.Key;
			array2[1, num3] = null;
			array2[2, num3] = 0;
			num3++;
		}
		o = array2;
	}

	/// <summary>Returns in Coordinated Universal Time (UTC) the current date and time used on the database server for the specified site.</summary>
	/// <returns>A System.DateTime value that indicates the current date and time on the database server. </returns>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</param>
	public static DateTime GetServerNow(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return web.ServerNow;
	}

	/// <param name="request"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static string GetExpandedWeeks(HttpRequest request)
	{
		if (request == null)
		{
			throw new ArgumentNullException("request");
		}
		string text = SPRequestParameterUtility.GetValue<string>(request, "ExpandedWeeks", SPRequestParameterSource.Form);
		if (text != null)
		{
			text = ((text.Length > 7) ? text.Substring(0, 7) : text);
			if (!IsValidStringInput("^[01]*$", text))
			{
				return null;
			}
		}
		return text;
	}

	/// <param name="request"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static string GetViewType(HttpRequest request)
	{
		if (request == null)
		{
			throw new ArgumentNullException("request");
		}
		string text = SPRequestParameterUtility.GetValue<string>(request, "CalendarPeriod", SPRequestParameterSource.Form);
		if (string.IsNullOrEmpty(text))
		{
			text = SPRequestParameterUtility.GetValue<string>(request, "CalendarPeriod");
		}
		if (text != null)
		{
			text = text.ToLower();
		}
		return text;
	}

	internal static bool IsNoScriptEnabled(SPSite site)
	{
		return (site.DenyPermissionsMask & SPBasePermissions.AddAndCustomizePages) == SPBasePermissions.AddAndCustomizePages;
	}

	internal static bool CheckSPMountPointSecurity(bool bThrow = false, bool bAllowPointPublishingSites = false)
	{
		SPContext current = SPContext.Current;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("CheckSPMountPointSecurity", TaggingUtilities.ReserveTag(6046340u), TaggingUtilities.ReserveTag(6046341u), TaggingUtilities.ReserveTag(6046342u));
		try
		{
			if (current != null)
			{
				bool flag = VariantConfiguration.IsExpFeatureToggleEnabled(current, ExpFeatureId.AddToOneDrive);
				bool flag2 = VariantConfiguration.IsExpFeatureToggleEnabled(current, ExpFeatureId.GroupsDocLibInOneDrive);
				bool flag3 = VariantConfiguration.IsExpFeatureToggleEnabled(current, ExpFeatureId.CSRSharingDialogAPI);
				if (flag || flag2 || flag3)
				{
					ULS.SendTraceTag(6373824u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "CheckSPMountPointSecurity; relevant flight configuration; AddToOneDrive: {0}, GroupsDocLibInOneDrive: {1}, CSRSharingDialog: {2}", flag, flag2, flag3);
					if (current.Web != null && current.Web.Site != null && (current.Web.WebTemplate == "SPSPERS" || (current.Web.WebTemplate.StartsWith("POINTPUBLISHING") && bAllowPointPublishingSites)))
					{
						if (IsNoScriptEnabled(current.Web.Site))
						{
							sPReliabilityMonitor.Success();
							return true;
						}
						string message = string.Format(CultureInfo.InvariantCulture, "MountPoint security error: NoScript isn't enabled on the host site. QueryString:({0})", new object[1] { (HttpContext.Current == null) ? "[HttpContext is null]" : ((HttpContext.Current.Request.Url == null) ? "[Uri is null]" : HttpContext.Current.Request.Url.Query) });
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046343u), message);
						throw new SPException("MountPoint security error: NoScript isn't enabled on the host site", -2130575139);
					}
					string message2 = string.Format(CultureInfo.InvariantCulture, "MountPoint security error: host web isn't a personal site. QueryString:({0})", new object[1] { (HttpContext.Current == null) ? "[HttpContext is null]" : ((HttpContext.Current.Request.Url == null) ? "[Uri is null]" : HttpContext.Current.Request.Url.Query) });
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046344u), message2);
					throw new SPException("MountPoint security error: host web isn't a personal site", -2130575138);
				}
				string message3 = string.Format(CultureInfo.InvariantCulture, "MountPoint security error: AddToOneDrive, GroupsDocLibInOneDrive or CSRSharingDialog isn't flighted in the current context. QueryString:({0})", new object[1] { (HttpContext.Current == null) ? "[HttpContext is null]" : ((HttpContext.Current.Request.Url == null) ? "[Uri is null]" : HttpContext.Current.Request.Url.Query) });
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046345u), message3);
				throw new SPException("MountPoint security error: AddToOneDrive, GroupsDocLibInOneDrive or CSRSharingDialog isn't flighted in the current context");
			}
			string message4 = string.Format(CultureInfo.InvariantCulture, "MountPoint security error: spContext is null. QueryString:({0})", new object[1] { (HttpContext.Current == null) ? "[HttpContext is null]" : ((HttpContext.Current.Request.Url == null) ? "[Uri is null]" : HttpContext.Current.Request.Url.Query) });
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046346u), message4);
			throw new SPException("MountPoint security error: spContext is null");
		}
		catch (Exception ex)
		{
			string message5 = string.Format(CultureInfo.InvariantCulture, "MountPoint security error: exception thrown. QueryString:({0}). e:({1})", new object[2]
			{
				(HttpContext.Current == null) ? "[HttpContext is null]" : ((HttpContext.Current.Request.Url == null) ? "[Uri is null]" : HttpContext.Current.Request.Url.Query),
				ex
			});
			sPReliabilityMonitor.UnexpectedFailure(message5);
			if (bThrow)
			{
				throw;
			}
		}
		return false;
	}

	private static void TryParseMountPointQueryStringParameters(HttpContext httpContext, out Guid remoteSiteId, out Guid remoteWebId, out Guid remoteFolderId)
	{
		remoteSiteId = SPRequestParameterUtility.TryGetValue<Guid?>(httpContext.Request, "RemoteSiteId") ?? Guid.Empty;
		remoteWebId = SPRequestParameterUtility.TryGetValue<Guid?>(httpContext.Request, "RemoteWebId") ?? Guid.Empty;
		remoteFolderId = SPRequestParameterUtility.TryGetValue<Guid?>(httpContext.Request, "RemoteFolderId") ?? Guid.Empty;
	}

	internal static bool TryParseMountPointQueryStringParametersCheckSecurity(out Guid remoteSiteId, out Guid remoteWebId, out Guid remoteFolderId, bool bThrow = false)
	{
		SPContext current = SPContext.Current;
		if (current != null && current.HttpRequestContext != null && current.HttpRequestContext.Request != null)
		{
			HttpContext httpRequestContext = current.HttpRequestContext;
			TryParseMountPointQueryStringParameters(httpRequestContext, out remoteSiteId, out remoteWebId, out remoteFolderId);
			if (remoteSiteId != Guid.Empty)
			{
				using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("TryParseMountPointQueryStringParametersCheckSecurity", TaggingUtilities.ReserveTag(6046347u), TaggingUtilities.ReserveTag(6046348u), TaggingUtilities.ReserveTag(6046349u));
				try
				{
					if (remoteWebId != Guid.Empty)
					{
						if (CheckSPMountPointSecurity(bThrow: true))
						{
							sPReliabilityMonitor.Success();
							return true;
						}
						string message = string.Format(CultureInfo.InvariantCulture, "TryParseMountPointQueryStringParametersCheckSecurity: Security check failed. QueryString:({0})", new object[1] { (HttpContext.Current == null) ? "[HttpContext is null]" : ((HttpContext.Current.Request.Url == null) ? "[Uri is null]" : HttpContext.Current.Request.Url.Query) });
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046350u), message);
						throw new SPException("TryParseMountPointQueryStringParametersCheckSecurity: Security check failed");
					}
					string message2 = string.Format(CultureInfo.InvariantCulture, "TryParseMountPointQueryStringParametersCheckSecurity: Missing remoteWebId. QueryString:({0})", new object[1] { (HttpContext.Current == null) ? "[HttpContext is null]" : ((HttpContext.Current.Request.Url == null) ? "[Uri is null]" : HttpContext.Current.Request.Url.Query) });
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046351u), message2);
					throw new SPException("TryParseMountPointQueryStringParametersCheckSecurity: Missing remoteWebId");
				}
				catch (Exception ex)
				{
					string message3 = string.Format(CultureInfo.InvariantCulture, "TryParseMountPointQueryStringParametersCheckSecurity: exception thrown. QueryString:({0}). e:({1})", new object[2]
					{
						(HttpContext.Current == null) ? "[HttpContext is null]" : ((HttpContext.Current.Request.Url == null) ? "[Uri is null]" : HttpContext.Current.Request.Url.Query),
						ex
					});
					sPReliabilityMonitor.UnexpectedFailure(message3);
					if (bThrow)
					{
						remoteFolderId = Guid.Empty;
						remoteSiteId = Guid.Empty;
						remoteWebId = Guid.Empty;
						throw;
					}
				}
			}
		}
		remoteFolderId = Guid.Empty;
		remoteSiteId = Guid.Empty;
		remoteWebId = Guid.Empty;
		return false;
	}

	internal static bool TryParseGroupDocLibQueryStringParametersCheckSecurity(out string groupSiteUrl, out Guid groupId, bool bThrow = false)
	{
		SPContext current = SPContext.Current;
		groupSiteUrl = null;
		groupId = Guid.Empty;
		if (current != null && current.HttpRequestContext != null && current.HttpRequestContext.Request != null)
		{
			HttpContext httpRequestContext = current.HttpRequestContext;
			groupSiteUrl = SPRequestParameterUtility.TryGetValue<string>(httpRequestContext.Request, "GroupSiteUrl");
			if (!string.IsNullOrWhiteSpace(groupSiteUrl))
			{
				using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("TryParseGroupDocLibQueryStringParametersCheckSecurity", TaggingUtilities.ReserveTag(6140295u), TaggingUtilities.ReserveTag(6140296u), TaggingUtilities.ReserveTag(6140297u));
				Guid? guid = SPRequestParameterUtility.TryGetValue<Guid?>(httpRequestContext.Request, "GroupId");
				if (!guid.HasValue || !(guid.Value != Guid.Empty))
				{
					string message = string.Format(CultureInfo.InvariantCulture, "TryParseGroupDocLibQueryStringParametersCheckSecurity: Missing GroupId. QueryString:({0})", new object[1] { (HttpContext.Current == null) ? "[HttpContext is null]" : ((HttpContext.Current.Request.Url == null) ? "[Uri is null]" : HttpContext.Current.Request.Url.Query) });
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6291657u), message);
					throw new SPException("TryParseGroupDocLibQueryStringParametersCheckSecurity: Missing GroupId");
				}
				try
				{
					if (CheckSPMountPointSecurity(bThrow: true))
					{
						groupId = guid.Value;
						sPReliabilityMonitor.Success();
						return true;
					}
					string message2 = string.Format(CultureInfo.InvariantCulture, "TryParseGroupDocLibQueryStringParametersCheckSecurity: Security check failed. QueryString:({0})", new object[1] { (HttpContext.Current == null) ? "[HttpContext is null]" : ((HttpContext.Current.Request.Url == null) ? "[Uri is null]" : HttpContext.Current.Request.Url.Query) });
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6140298u), message2);
					throw new SPException("TryParseGroupDocLibQueryStringParametersCheckSecurity: Security check failed");
				}
				catch (Exception ex)
				{
					string message3 = string.Format(CultureInfo.InvariantCulture, "TryParseGroupDocLibQueryStringParametersCheckSecurity: exception thrown. QueryString:({0}). e:({1})", new object[2]
					{
						(HttpContext.Current == null) ? "[HttpContext is null]" : ((HttpContext.Current.Request.Url == null) ? "[Uri is null]" : HttpContext.Current.Request.Url.Query),
						ex
					});
					sPReliabilityMonitor.UnexpectedFailure(message3);
					if (bThrow)
					{
						throw;
					}
				}
			}
		}
		return false;
	}

	internal static void ForwardToMountedFolderLocationIfNecessary()
	{
		SPContext current = SPContext.Current;
		if (current == null)
		{
			return;
		}
		HttpContext current2 = HttpContext.Current;
		if (current2 == null || SPRequestModule.IsCsomRestRequest(current2) || !IsCompatibilityLevel15Up)
		{
			return;
		}
		TryParseMountPointQueryStringParameters(current2, out var remoteSiteId, out var remoteWebId, out var remoteFolderId);
		if (!(remoteSiteId != Guid.Empty) || !(remoteWebId != Guid.Empty) || !(remoteFolderId != Guid.Empty) || CheckSPMountPointSecurity())
		{
			return;
		}
		try
		{
			using SPSite sPSite = new SPSite(remoteSiteId);
			using SPWeb sPWeb = sPSite.OpenWeb(remoteWebId);
			SPFolder folder = sPWeb.GetFolder(remoteFolderId);
			if (folder != null && folder.Exists)
			{
				Redirect(SPUrlUtility.CombineUrl(sPSite.Url, folder.Url), SPRedirectFlags.Trusted, current2);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7099030u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Unable to forward user to location of mounted folder: {0}", ex);
		}
	}

	internal static string GetRemoteListQueryStringParameters(bool includeRemoteFolderId = false, bool includeMountPointPrefix = false)
	{
		StringBuilder stringBuilder = new StringBuilder();
		string groupSiteUrl;
		Guid groupId;
		if (TryParseMountPointQueryStringParametersCheckSecurity(out var remoteSiteId, out var remoteWebId, out var remoteFolderId))
		{
			if (includeRemoteFolderId)
			{
				if (remoteFolderId == Guid.Empty)
				{
					return null;
				}
				stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "&{0}={1}&{2}={3}&{4}={5}", "RemoteSiteId", remoteSiteId, "RemoteWebId", remoteWebId, "RemoteFolderId", remoteFolderId);
			}
			else
			{
				stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "&{0}={1}&{2}={3}", "RemoteSiteId", remoteSiteId, "RemoteWebId", remoteWebId);
			}
		}
		else if (TryParseGroupDocLibQueryStringParametersCheckSecurity(out groupSiteUrl, out groupId) && !string.IsNullOrWhiteSpace(groupSiteUrl))
		{
			stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "&{0}={1}&{2}={3}", "GroupSiteUrl", groupSiteUrl, "GroupId", groupId);
		}
		if (stringBuilder.Length > 0)
		{
			if (includeMountPointPrefix)
			{
				string text = SPRequestParameterUtility.TryGetValue<string>(HttpContext.Current.Request, "MPPrefix");
				if (!string.IsNullOrEmpty(text))
				{
					stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "&{0}={1}", new object[2]
					{
						"MPPrefix",
						SPHttpUtility.UrlKeyValueEncode(text)
					});
				}
			}
			return stringBuilder.ToString();
		}
		return null;
	}

	private static string getParameterFromSource(HttpRequest request, string parameterName)
	{
		string value = SPRequestParameterUtility.GetValue<string>(request, "Source");
		if (!string.IsNullOrEmpty(value) && value.IndexOf(parameterName) > 0)
		{
			int num = value.IndexOf("?");
			if (num > 0)
			{
				num = value.IndexOf(parameterName, num);
				if (num > 0)
				{
					int num2 = value.IndexOf("=", num);
					if (num2 > 0)
					{
						num2++;
						num = value.IndexOf("&", num2);
						if (num > 0)
						{
							return value.Substring(num2, num - num2);
						}
						return value.Substring(num2, value.Length - num2);
					}
				}
			}
		}
		return null;
	}

	/// <param name="request"></param>
	/// <param name="web"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static string GetSelectedDate(HttpRequest request, SPWeb web)
	{
		return GetSelectedDateFromSource(request, web, useSourceParameter: false);
	}

	/// <param name="request"></param>
	/// <param name="web"></param>
	/// <param name="useSourceParameter"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static string GetSelectedDateFromSource(HttpRequest request, SPWeb web, bool useSourceParameter)
	{
		if (request == null)
		{
			throw new ArgumentNullException("request");
		}
		string text = SPRequestParameterUtility.GetValue<string>(request, "CalendarDate", SPRequestParameterSource.Form);
		if (string.IsNullOrEmpty(text))
		{
			text = SPRequestParameterUtility.GetValue<string>(request, "CalendarDate");
			if (string.IsNullOrEmpty(text) && useSourceParameter)
			{
				text = SPHttpUtility.UrlKeyValueDecode(getParameterFromSource(request, "CalendarDate"));
			}
		}
		return text;
	}

	/// <param name="request"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static string GetSelectedTime(HttpRequest request)
	{
		return GetSelectedTimeFromSource(request, useSourceParameter: false);
	}

	/// <param name="request"></param>
	/// <param name="useSourceParameter"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static string GetSelectedTimeFromSource(HttpRequest request, bool useSourceParameter)
	{
		if (request == null)
		{
			throw new ArgumentNullException("request");
		}
		string text = SPRequestParameterUtility.GetValue<string>(request, "CalendarTime", SPRequestParameterSource.Form);
		if (!IsValidStringInput("^\\d{1,2}:\\d{1,2}$", text))
		{
			if (string.IsNullOrEmpty(text))
			{
				text = SPRequestParameterUtility.GetValue<string>(request, "CalendarTime");
				if (string.IsNullOrEmpty(text) && useSourceParameter)
				{
					string parameterFromSource = getParameterFromSource(request, "CalendarTime");
					if (!string.IsNullOrEmpty(parameterFromSource))
					{
						text = parameterFromSource;
					}
				}
				if (!IsValidStringInput("^\\d{1,2}:\\d{1,2}$", text))
				{
					return null;
				}
			}
			Regex regex = new Regex("(:)");
			string[] array = regex.Split(text);
			int num = int.Parse(array[0], CultureInfo.InvariantCulture);
			int num2 = int.Parse(array[2], CultureInfo.InvariantCulture);
			if (num < 0 || num > 23)
			{
				return null;
			}
			if (num2 < 0 || num2 > 59)
			{
				return null;
			}
		}
		return text;
	}

	/// <param name="timeZone"></param>
	public static TimeSpan GetTimeSpanFromTimeZone(SPTimeZone timeZone)
	{
		if (timeZone == null)
		{
			throw new ArgumentNullException("timeZone");
		}
		DateTime utcNow = DateTime.UtcNow;
		return timeZone.UTCToLocalTime(utcNow).Subtract(utcNow);
	}

	public static string GetUploadedSolutionOp(SPSite site, string solutionId, string solutionHash)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		string result = null;
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetSolutionInfo(site.ID, null, new Guid(solutionId), 1))
		{
			using SqlDataReader sqlDataReader = site.SqlSession.ExecuteReader(sPSqlCommand);
			if (sqlDataReader.Read())
			{
				string text = sqlDataReader.GetString(0);
				if (text != solutionHash)
				{
					result = "UPG";
				}
			}
			else
			{
				result = "ACT";
			}
		}
		return result;
	}

	internal static bool HideTaiwanCalendar(SPWeb spWeb, int localeId)
	{
		bool result = true;
		if (spWeb == null)
		{
			throw new ArgumentNullException("spWeb");
		}
		if ((spWeb.Language == 1028 && localeId != 2052 && localeId != 3076 && localeId != 5124) || (spWeb.Language != 2052 && localeId == 1028))
		{
			CultureInfo cultureInfo = new CultureInfo(1028, useUserOverride: false);
			Calendar calendar = new TaiwanCalendar();
			cultureInfo.DateTimeFormat.Calendar = calendar;
			if (cultureInfo.DateTimeFormat.GetEraName(1).Length > 0)
			{
				result = false;
			}
		}
		return result;
	}

	/// <param name="regexp"></param>
	/// <param name="newValue"></param>
	public static bool IsValidStringInput(string regexp, string newValue)
	{
		Regex regex = new Regex(regexp);
		if (string.IsNullOrEmpty(newValue) || !regex.IsMatch(newValue))
		{
			return false;
		}
		return true;
	}

	/// <param name="control"></param>
	/// <param name="type"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static Control GetParentControl(Control control, Type type)
	{
		if (control == null)
		{
			throw new ArgumentNullException("control");
		}
		Control parent = control.Parent;
		bool flag = false;
		while (parent != null && !(parent is HtmlForm))
		{
			Type[] interfaces = parent.GetType().GetInterfaces();
			for (int i = 0; i < interfaces.Length; i++)
			{
				if (interfaces[i] == type)
				{
					flag = true;
				}
			}
			if (parent.GetType() == type)
			{
				flag = true;
			}
			if (flag)
			{
				return parent;
			}
			parent = parent.Parent;
		}
		return null;
	}

	internal static Control CreateServerControlFromAssembly(string sControlAssembly, string sControlClass, SPWeb web)
	{
		Assembly assembly = null;
		Type type = null;
		try
		{
			assembly = SPAssemblyLoader.Load(sControlAssembly);
			type = assembly.GetType(sControlClass, throwOnError: true, ignoreCase: false);
			string unsafeErrorMessage = null;
			if (!web.SafeControls.IsSafeControl(web.IsAppWeb, type, out unsafeErrorMessage))
			{
				throw new ArgumentException(SPResource.GetString("ControlIsNotSafeControl", sControlAssembly, sControlClass, web.Url, unsafeErrorMessage));
			}
			object obj = Activator.CreateInstance(type);
			return (Control)obj;
		}
		catch (SystemException ex)
		{
			ULS.SendTraceTag(926246757u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "{0}", string.Format(CultureInfo.InvariantCulture, "Failed to create a control from assembly '{0}', class '{1}': {2}", new object[3] { sControlAssembly, sControlClass, ex.Message }));
			throw;
		}
	}

	internal static Control CreateUserControlFromVirtualPath(TemplateControl tctlPage, string sControlPath, SPWeb web)
	{
		try
		{
			string text = sControlPath;
			if (text.StartsWith("~"))
			{
				text = text.Substring(1);
			}
			if (!web.SafeControls.IsSafeControl(web.IsAppWeb, text))
			{
				throw new ArgumentException(SPResource.GetString("UserControlNotSafeControl", sControlPath, web.Url));
			}
			return tctlPage.LoadControl(sControlPath);
		}
		catch (SystemException ex)
		{
			ULS.SendTraceTag(946155886u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "{0}", string.Format(CultureInfo.InvariantCulture, "Failed to create a user control from virtual path '{0}': {1}", new object[2] { sControlPath, ex.Message }));
			throw;
		}
	}

	internal static MemberInfo GetControlPropertyOrField(Type typeControl, string sFullPropertyName)
	{
		Type type = typeControl;
		PropertyInfo propertyInfo = null;
		FieldInfo fieldInfo = null;
		string text = MapNameToPropertyName(sFullPropertyName);
		int num = 0;
		while (num < text.Length)
		{
			string text2 = null;
			int num2 = text.IndexOf('.', num);
			if (num2 < 0)
			{
				text2 = text.Substring(num);
				num = text.Length;
			}
			else
			{
				text2 = text.Substring(num, num2 - num);
				num = num2 + 1;
			}
			BindingFlags bindingFlags = BindingFlags.IgnoreCase | BindingFlags.Instance | BindingFlags.Static | BindingFlags.Public;
			try
			{
				propertyInfo = type.GetProperty(text2, bindingFlags);
			}
			catch (AmbiguousMatchException)
			{
				bindingFlags |= BindingFlags.DeclaredOnly;
				propertyInfo = type.GetProperty(text2, bindingFlags);
			}
			if (propertyInfo == null)
			{
				fieldInfo = type.GetField(text2, bindingFlags);
				if (fieldInfo == null)
				{
					break;
				}
			}
			text2 = null;
			type = ((!(propertyInfo != null)) ? fieldInfo.FieldType : propertyInfo.PropertyType);
		}
		if (propertyInfo != null)
		{
			return propertyInfo;
		}
		return fieldInfo;
	}

	internal static string MapNameToPropertyName(string attrName)
	{
		return attrName.Replace('-', '.');
	}

	internal static void SetPropertyOnControl(Control ctl, string sPropName, string sPropValue)
	{
		if (ctl != null && !string.IsNullOrEmpty(sPropName))
		{
			Type type = ctl.GetType();
			string key = type.AssemblyQualifiedName + ";" + sPropName;
			MemberInfo memberInfo = m_memberInfoCacheTable[key];
			if (memberInfo == null)
			{
				memberInfo = GetControlPropertyOrField(type, sPropName);
				m_memberInfoCacheTable[key] = memberInfo;
			}
			PropertyInfo propertyInfo = memberInfo as PropertyInfo;
			FieldInfo fieldInfo = memberInfo as FieldInfo;
			if (propertyInfo == null && fieldInfo == null)
			{
				string text = SPResource.GetString("NoPropertyOrFieldForType", sPropName, ctl.GetType().Name);
				ULS.SendTraceTag(926246758u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "{0}", text);
				throw new MissingMethodException(text);
			}
			Type type2 = null;
			type2 = ((!(propertyInfo != null)) ? fieldInfo.FieldType : propertyInfo.PropertyType);
			object value = ((!type2.IsEnum) ? Convert.ChangeType(sPropValue, type2, CultureInfo.InvariantCulture) : Enum.Parse(type2, sPropValue, ignoreCase: true));
			if (propertyInfo != null)
			{
				propertyInfo.SetValue(ctl, value, null);
			}
			else
			{
				fieldInfo.SetValue(ctl, value);
			}
		}
	}

	internal static void SetPropertiesOnControlFromXml(Control ctl, XmlNode xnPropertiesParent)
	{
		XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(xnPropertiesParent.OwnerDocument.NameTable);
		xmlNamespaceManager.AddNamespace("wss", "http://schemas.microsoft.com/sharepoint/");
		string xpath = "wss:Property";
		XmlNodeList xmlNodeList = xnPropertiesParent.SelectNodes(xpath, xmlNamespaceManager);
		try
		{
			foreach (XmlNode item in xmlNodeList)
			{
				string value = item.Attributes["Name"].Value;
				string innerText = item.InnerText;
				try
				{
					SetPropertyOnControl(ctl, value, innerText);
				}
				catch (MissingMethodException ex)
				{
					ULS.SendTraceTag(926246759u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "{0}", string.Format(CultureInfo.InvariantCulture, "Failed to set the '{0}' property on type '{1}': {2}", new object[3]
					{
						value,
						ctl.GetType().Name,
						ex.Message
					}));
				}
			}
		}
		catch (Exception ex2)
		{
			string outerXml = xnPropertiesParent.OuterXml;
			string text = string.Format(CultureInfo.InvariantCulture, "Failed to set properties on a control of type '{0}' using XML:\n{1}\nException: {2}", new object[3]
			{
				ctl.GetType().Name,
				(outerXml != null) ? outerXml : "<EmptyXml />",
				ex2.Message
			});
			ULS.SendTraceTag(926246760u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "{0}", text);
			throw;
		}
	}

	/// <param name="spWeb"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void SetThreadCulture(SPWeb spWeb)
	{
		Microsoft.SharePoint.WebPartPages.Utility.SetThreadCulture(spWeb, force: true);
	}

	/// <param name="culture"></param>
	/// <param name="uiCulture"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void SetThreadCulture(CultureInfo culture, CultureInfo uiCulture)
	{
		Microsoft.SharePoint.WebPartPages.Utility.SetThreadCulture(culture, uiCulture, force: true);
	}

	/// <param name="source"></param>
	/// <param name="defaultResourceFile"></param>
	/// <param name="language"></param>
	public static string GetLocalizedString(string source, string defaultResourceFile, uint language)
	{
		using SPRequestAny sPRequestAny = SPFarm.RequestAny;
		return sPRequestAny.Request.LocalizeText(source, language, defaultResourceFile, fIsXml: false);
	}

	[ClientCallableMethod(Name = "GetLocalizedString", OperationType = OperationType.Read)]
	internal static string GetLocalizedString_Client(string source, string defaultResourceFile, int language)
	{
		if (language < 0)
		{
			throw GetStandardArgumentException("language");
		}
		return GetLocalizedString(source, defaultResourceFile, (uint)language);
	}

	public static string GetVersionedLocalizedString15(string source, string defaultResourceFile, uint language)
	{
		int contextCompatibilityLevel = ContextCompatibilityLevel;
		if (contextCompatibilityLevel >= 15)
		{
			source += "_15";
		}
		return GetLocalizedString(source, defaultResourceFile, language);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static Stream ExecuteCobaltRequest(Stream inputStream, SPFile spFile = null, QuotaLimits quotaLimits = null)
	{
		ProtocolReader.Create(Atom.CreateFromStream(inputStream), out var protocolReader, out var protocolWriter, quotaLimits);
		DisposalEscrow disposalEscrow = new DisposalEscrow("ExecuteCobaltRequest");
		using (new PushDisposalEscrow(disposalEscrow))
		{
			try
			{
				ExecuteCobaltRequestInternal(protocolReader, protocolWriter, disposalEscrow, spFile);
			}
			catch (Exception)
			{
				disposalEscrow.Dispose();
				throw;
			}
			return new StreamDisposalWrapper(new StreamFromBytes(protocolWriter.FinishAndGetAtom(), 0uL), disposalEscrow);
		}
	}

	private static void PerformSandboxOperation(SandboxCommunicator communicator, ExecuteCellStorageBinaryRequestParameters paramVals)
	{
		using SandboxServerBigBridge sandboxServerBigBridge = new SandboxServerBigBridge(paramVals.spfile);
		paramVals.WriteInputParamsToPipe(communicator, sandboxServerBigBridge);
		if (sandboxServerBigBridge.EventLoopFor(SandboxMessageType.ExecuteCellStorageRequest, communicator))
		{
			paramVals.partitionID = communicator.UnmarshalGuid();
			paramVals.etagReturn = communicator.UnmarshalString();
			paramVals.allRequestSucceeded = communicator.UnmarshalBool();
			paramVals.coalesceHRESULT = communicator.UnmarshalInt32();
			paramVals.coalesceErrorMessage = communicator.UnmarshalString();
			paramVals.fWriteOccured = communicator.UnmarshalBool();
			paramVals.containHotboxData = communicator.UnmarshalBool();
			paramVals.haveOnlyDemotionChanges = communicator.UnmarshalBool();
			paramVals.binaryReqCountQuota = communicator.UnmarshalInt32();
			paramVals.responseStream = communicator.UnmarshalStreamFromSandbox();
			return;
		}
		throw new Win32Exception(communicator.UnmarshalInt32());
	}

	internal static void AddCanaryHeaderToResponse(HttpContext context)
	{
		ULS.SendTraceTag(546636u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "Adding Canary Header To The Response");
		if (context == null)
		{
			return;
		}
		try
		{
			if (context.Items["X-RequestDigest"] != null && context.Items["X-RequestDigest"] is SPStringCallback sPStringCallback && !string.IsNullOrEmpty(sPStringCallback.StringResult))
			{
				context.Response.AppendHeader("X-RequestDigest", sPStringCallback.StringResult);
				ULS.SendTraceTag(546637u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "Canary Header added");
				context.Items["X-RequestDigest"] = null;
			}
		}
		catch (HttpException ex)
		{
			ULS.SendTraceTag(546638u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "ERROR: An exception was thrown while adding a header: {0}", ex.ToString());
		}
	}

	private static bool GetIsHSTSEnabled()
	{
		bool result = false;
		try
		{
			result = ((!SPContext.IsCurrentContextInitialized || SPContext.Current == null || SPContext.Current.Web == null || !SPContext.Current.Web.PublicPropertiesInited) ? VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.HSTSEnable) : VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.HSTSEnable));
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "GetIsHSTSEnabled: Exception while fetching flight status, returning false.  Message: {0}\tStackTrace: {1}", ex.Message, ex.StackTrace);
		}
		return result;
	}

	internal static void AddHstsHeaderToResponse(HttpContext context)
	{
		if (!GetIsHSTSEnabled() || context == null || !context.Request.IsSecureConnection)
		{
			return;
		}
		try
		{
			SPWebApplication contextWebApplication = SPControl.GetContextWebApplication(context);
			if (contextWebApplication != null)
			{
				SPHttpStrictTransportSecuritySettings httpStrictTransportSecuritySettings = contextWebApplication.HttpStrictTransportSecuritySettings;
				if (httpStrictTransportSecuritySettings.IsEnabled)
				{
					ULS.SendTraceTag(6382977u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "Adding HSTS Header To the Response");
					HttpResponse response = context.Response;
					if (response.Headers["Strict-Transport-Security"] == null)
					{
						int maxAge = httpStrictTransportSecuritySettings.MaxAge;
						response.AppendHeader("Strict-Transport-Security", string.Format(CultureInfo.InvariantCulture, "max-age={0}", new object[1] { maxAge }));
					}
				}
			}
			else
			{
				ULS.SendTraceTag(6382978u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Not adding HSTS header because WebApplication is null for page [{0}] from Referer [{1}]", new object[2]
				{
					context.Request.FilePath,
					context.Request.UrlReferrer
				}));
			}
		}
		catch (HttpException ex)
		{
			ULS.SendTraceTag(6382979u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "ERROR: An exception was thrown while adding the HSTS header: {0}", ex.ToString());
		}
	}

	internal static bool NeedsServerFileRename(string filename, bool encoded)
	{
		if (encoded)
		{
			if (!filename.Contains("%25"))
			{
				return filename.Contains("%23");
			}
			return true;
		}
		if (!filename.Contains("%"))
		{
			return filename.Contains("#");
		}
		return true;
	}

	internal static bool NeedsClientFileRestore(string filename)
	{
		if (!filename.Contains("\u200b％"))
		{
			return filename.Contains("\u200b＃");
		}
		return true;
	}

	internal static string GetRenamedServerFilename(string filename, bool encoded)
	{
		if (encoded)
		{
			filename = filename.Replace("%25", "\u200b％");
			filename = filename.Replace("%23", "\u200b＃");
		}
		else
		{
			filename = filename.Replace("%", "\u200b％");
			filename = filename.Replace("#", "\u200b＃");
		}
		return filename;
	}

	internal static string GetOriginalClientFilename(string filename, bool encoded)
	{
		if (encoded)
		{
			filename = filename.Replace("\u200b％", "%25");
			filename = filename.Replace("\u200b＃", "%23");
		}
		else
		{
			filename = filename.Replace("\u200b％", "%");
			filename = filename.Replace("\u200b＃", "#");
		}
		return filename;
	}

	internal static bool AllowPercentAndPuntInFileNames()
	{
		SPFarm local = SPFarm.Local;
		bool result = false;
		if (local != null)
		{
			ISet<int> serverDebugFlags = local.ServerDebugFlags;
			if (serverDebugFlags.Contains(3001))
			{
				result = true;
			}
		}
		return result;
	}

	internal static SPFile GetSpFileByUrl(string url, string renamedUrl, bool? expectNoFileExists, SPWeb spWeb)
	{
		SPFile file = spWeb.GetFile(url);
		if (!string.IsNullOrEmpty(url) && !string.IsNullOrEmpty(renamedUrl) && url != renamedUrl && !file.Exists && expectNoFileExists != true)
		{
			if (AllowPercentAndPuntInFileNames())
			{
				ULS.SendTraceTag(6894617u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "Cobalt request received for percent/punt file, and AllowPercentAndPuntInFileNames is true -- attempting fallback to encoded URL.");
				file = spWeb.GetFile(renamedUrl);
			}
			else
			{
				ULS.SendTraceTag(6894618u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "Cobalt request received for percent/punt file, but AllowPercentAndPuntInFileNames is false.");
			}
		}
		return file;
	}

	internal static CobaltEndpoint GetCobaltEndpointForFile(SPFile spFile)
	{
		return new CobaltEndpointImpl(spFile);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal static void ExecuteCobaltRequestBatch(RequestBatch requestBatch, DisposalEscrow disposalEscrow, SPFile spFile = null, string loggingTag = null, SPFileSaveBinaryParameters saveBinaryParams = null)
	{
		using (new LogScope(Log.Tag.Host, Log.Level.Verbose, Log.LogFlags.LogElapsedTime, "ExecuteCobaltRequestBatch"))
		{
			using RequestBatchCobaltRoundtripManager requestBatchCobaltRoundtripManager = new RequestBatchCobaltRoundtripManager(disposalEscrow, requestBatch);
			requestBatchCobaltRoundtripManager.StsCellRequestProcessor.SaveBinaryParams = saveBinaryParams;
			ExecuteCobaltRequestInternal(requestBatchCobaltRoundtripManager, disposalEscrow, spFile, loggingTag);
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal static void ExecuteCobaltRequestInternal(ProtocolReader protocolReader, ProtocolWriter protocolWriter, DisposalEscrow disposalEscrow, SPFile spFile = null, string loggingTag = null)
	{
		using ProtocolCobaltRoundtripManager roundtripManager = new ProtocolCobaltRoundtripManager(disposalEscrow, protocolReader, protocolWriter);
		ExecuteCobaltRequestInternal(roundtripManager, disposalEscrow, spFile, loggingTag);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal static void ExecuteCobaltRequestInternal(CobaltRoundtripManager roundtripManager, DisposalEscrow disposalEscrow, SPFile spFile = null, string loggingTag = null, bool allowLogInterceptor = true)
	{
		SPWeb web;
		if (spFile == null)
		{
			if (SPContext.Current == null)
			{
				throw new ArgumentException("Must pass in spFile if there is no SPContext.Current", "spFile");
			}
			web = SPContext.Current.Web;
		}
		else
		{
			web = spFile.Web;
		}
		if (!allowLogInterceptor)
		{
			roundtripManager.DisallowLogInterceptor = true;
		}
		roundtripManager.LoggingTag = loggingTag;
		string text = null;
		string text2 = null;
		string text3 = null;
		string text4 = null;
		bool flag = false;
		Guid guid = ((web != null && web.Site != null) ? web.Site.ID : Guid.Empty);
		string partionKey = ((guid != Guid.Empty) ? guid.ToString() : null);
		using ComponentMonitorThreadResults componentMonitorThreadResults = new ComponentMonitorThreadResults(enableMonitoring: true);
		using SPMonitoredScope sPMonitoredScope = (SPMonitoredScope)SPMonitoredScopeFactory.Create(TaggingUtilities.ReserveTag(6136923u), ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "ExecuteCobaltRequestInternal");
		SPMonitoredScope sPMonitoredScope2 = sPMonitoredScope;
		if (HttpContext.Current != null)
		{
			SPMonitoredScope sPMonitoredScope3 = HttpContext.Current.Items["Microsoft.SharePoint.Utilities.SPMonitoredScope"] as SPMonitoredScope;
			sPMonitoredScope2 = sPMonitoredScope3 ?? sPMonitoredScope;
		}
		using CobaltResourceMonitorImpl cobaltResourceMonitorImpl = new CobaltResourceMonitorImpl(sPMonitoredScope2, disposeMonitoredScope: false);
		using ComponentMonitor componentMonitor = ComponentMonitor.Create(ComponentId.SharePoint);
		using (AbsHostServices.CreateAbsMetricsProvider(ULS.CorrelationGetVisibleID(), partionKey))
		{
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				Error error = null;
				LogWriter interceptLogWriters = GlobalLogWriter.Singleton.InterceptLogWriters;
				try
				{
					roundtripManager.PrepareRoundtrip();
					using (new LogScope(Log.Tag.Host, Log.Level.Verbose, "Cobalt Server Request Execution"))
					{
						DiagnosticRoundtripOption diagnosticRoundtripOption = roundtripManager.RequestBatch.RoundtripOptions.OptionOrNull<DiagnosticRoundtripOption>();
						componentMonitorThreadResults.IsMonitoringEnabled = (diagnosticRoundtripOption != null && diagnosticRoundtripOption.Input.GetTelemetryInfo) || SPFarm.CheckFlag(ServerDebugFlags.EnableCobaltComponentMonitoring);
						bool? flag2 = null;
						foreach (Request request in roundtripManager.RequestBatch.Requests)
						{
							if (!request.RoundtripOptions.HasOption<GenericRoundtripOption>())
							{
								continue;
							}
							GenericRoundtripOption genericRoundtripOption = request.GenericRoundtripOption;
							if (string.IsNullOrEmpty(text))
							{
								text = genericRoundtripOption.Input.DocUrl;
								text3 = genericRoundtripOption.Input.ResourceId;
								text4 = genericRoundtripOption.Input.ParentFolderResourceId;
								flag = genericRoundtripOption.Input.UseResourceId;
								if (!string.IsNullOrEmpty(text))
								{
									if (request.RequestOptions.HasOption<WssCellRequestOption>() && request.WssCellRequestOption.Input.ExpectNoFileExists.HasValue)
									{
										flag2 = request.WssCellRequestOption.Input.ExpectNoFileExists.Value;
									}
									if (!flag2.HasValue && request is PutChangesRequest && request.InputObject is PutChangesRequest.InputType inputType)
									{
										flag2 = inputType.ClientKnowledge == null || inputType.ClientKnowledge.KnowsNothing;
									}
									if (!flag2.HasValue && request.RequestCategory == RequestCategory.DocMetaInfoAndVersions)
									{
										flag2 = false;
									}
								}
							}
							if (string.IsNullOrEmpty(text2))
							{
								text2 = genericRoundtripOption.Input.CorrelationId;
							}
							if (!string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(text2))
							{
								break;
							}
						}
						if (spFile == null && string.IsNullOrEmpty(text))
						{
							throw new ErrorException(new Error(ErrorValue.InvalidUrl));
						}
						if (!string.IsNullOrEmpty(text2))
						{
							ULS.SendTraceTag(524381u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Correlation provided by the client: {0}", new object[1] { text2 }));
						}
						bool flag3 = false;
						bool flag4 = false;
						if (!string.IsNullOrEmpty(text))
						{
							if (text.Contains("%23"))
							{
								ULS.SendTraceTag(5629200u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "Filename contains hash");
								flag4 = true;
							}
							if (text.Contains("%25"))
							{
								ULS.SendTraceTag(5629201u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "Filename contains percent");
								flag3 = true;
							}
						}
						if (spFile == null)
						{
							if (!web.Exists)
							{
								throw new ErrorException(new Error(ErrorValue.InvalidWebUrl));
							}
							EnsureAuthentication(web);
							if (!web.DoesUserHavePermissions(SPBasePermissions.UseRemoteAPIs))
							{
								throw new ErrorException(new Error(ErrorValue.FileUnauthorizedAccess));
							}
							string text5 = string.Empty;
							if (!string.IsNullOrEmpty(text) && NeedsServerFileRename(text, encoded: true))
							{
								text5 = GetRenamedServerFilename(text, encoded: true);
								string dirName = string.Empty;
								string leafName = string.Empty;
								Microsoft.SharePoint.WebPartPages.Utility.SplitUrl(text, out dirName, out leafName);
								if (NeedsServerFileRename(leafName, encoded: true))
								{
									ULS.SendTraceTag(5871320u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "User is trying to sync a file whose name contains special char(s).");
								}
								if (NeedsServerFileRename(dirName, encoded: true))
								{
									ULS.SendTraceTag(5871321u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "User is trying to sync a file which is under a folder whose name contains special char(s).");
								}
							}
							if (AllowPercentAndPuntInFileNames())
							{
								bool? flag5 = flag2;
								if (flag5 == true && flag5.HasValue && !string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(text5))
								{
									text = text5;
									ULS.SendTraceTag(5871322u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Initial sync of file which name contains special char(s). [Percent: {0}] [Punt: {1}]", new object[2] { flag3, flag4 }));
								}
							}
							if (flag && !string.IsNullOrEmpty(text3))
							{
								if (!Guid.TryParse(text3, out var result))
								{
									Error error2 = new Error(ErrorValue.ResourceIdDoesNotExist);
									error2.ChainedError = new Error(ErrorValue.InvalidResourceIdFormat);
									throw new ErrorException(error2);
								}
								spFile = web.GetFile(result);
								if (spFile == null || !spFile.Exists)
								{
									SPFile spFileByUrl = GetSpFileByUrl(text, text5, flag2, web);
									ErrorValue errorValue = ((spFileByUrl == null || !spFileByUrl.Exists) ? ErrorValue.ResourceIdDoesNotExist : ErrorValue.ResourceIdDoesNotMatch);
									throw new ErrorException(new Error(errorValue));
								}
								text = spFile.FullUrl;
							}
							else
							{
								if (flag2.HasValue && flag2.Value && flag && !string.IsNullOrEmpty(text4))
								{
									if (!Guid.TryParse(text4, out var result2))
									{
										Error error3 = new Error(ErrorValue.ParentFolderResourceIdDoesNotExist);
										error3.ChainedError = new Error(ErrorValue.InvalidResourceIdFormat);
										throw new ErrorException(error3);
									}
									SPFolder folder = web.GetFolder(result2);
									if (!folder.Exists)
									{
										throw new ErrorException(new Error(ErrorValue.ParentFolderResourceIdDoesNotExist));
									}
									string text6 = folder.Url;
									if (!text6.EndsWith("/", StringComparison.CurrentCultureIgnoreCase))
									{
										text6 += "/";
									}
									text = text6 + Path.GetFileName(text);
								}
								spFile = GetSpFileByUrl(text, text5, flag2, web);
							}
							EnsureFileSupportedByClient(spFile, roundtripManager.RequestBatch);
							if (!string.IsNullOrEmpty(text) && NeedsClientFileRestore(text) && spFile.Exists && flag2 == true)
							{
								ULS.SendTraceTag(5871323u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.High, "A filename containing rename token has been tried to sync to server where the same name file already exist.");
								throw new ErrorException(new Error(ErrorValue.InvalidUrl));
							}
						}
						if (spFile.Web.CurrentUser == null || (diagnosticRoundtripOption != null && diagnosticRoundtripOption.Input.ForcedRequestBatchFailures.HasFlag(ForcedRequestBatchFailures.FileUnauthorizedAccess)))
						{
							throw new ErrorException(new Error(ErrorValue.FileUnauthorizedAccess));
						}
						string fullUrl = GetFullUrl(web.Site, web.ServerRelativeUrl);
						roundtripManager.SetFile(spFile, web, text, fullUrl);
						if (spFile.IsIRMed || (diagnosticRoundtripOption != null && diagnosticRoundtripOption.Input.ForcedRequestBatchFailures.HasFlag(ForcedRequestBatchFailures.IrmProtected)))
						{
							throw new ErrorException(new Error(ErrorValue.IrmDocLibarysOnlySupportWebDav));
						}
						if (spFile.Exists && spFile.StreamSchema.GetCobaltFileSchema() == CobaltFilePartition.Schema.StreamBlobVirtual)
						{
							Error error4 = new Error(ErrorValue.IrmDocLibarysOnlySupportWebDav, "File schema doesn't support Cobalt request to the content partition.");
							error4.ChainedError = new Error(ErrorValue.UriCurrentlyOnlySupportWebDav);
							Error error5 = error4;
							throw new ErrorException(error5);
						}
						if (roundtripManager.RequestBatch.CoreRoundtripOption.Input.UserAgent.Client == UserAgentClient.Known.MsoSync)
						{
							Guid machineId = default(Guid);
							Guid domainGuid = default(Guid);
							GenericPropertiesRoundtripOption genericPropertiesRoundtripOption = roundtripManager.RequestBatch.RoundtripOptions.OptionOrNull<GenericPropertiesRoundtripOption>();
							if (genericPropertiesRoundtripOption != null)
							{
								if (genericPropertiesRoundtripOption.Input.Properties.TryGetProperty("ClientMachineDomainGuid", out var property))
								{
									try
									{
										domainGuid = property.GetAs<GuidPropertyValue>().Value;
									}
									catch (Exception ex)
									{
										ULS.SendTraceTag(7996956u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Unexpected, "domainGuid was present, but GetAs<GuidPropertyValue> threw for it and thus it will not be reported. Exception details: {0}", ex.ToString());
									}
								}
								if (genericPropertiesRoundtripOption.Input.Properties.TryGetProperty("ClientMachineId", out var property2))
								{
									try
									{
										machineId = property2.GetAs<GuidPropertyValue>().Value;
									}
									catch (Exception ex2)
									{
										ULS.SendTraceTag(7996957u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Unexpected, "domainGuid was present, but GetAs<GuidPropertyValue> threw for it and thus it will not be reported. Exception details: {0}", ex2.ToString());
									}
								}
							}
							if (EventLogInfo.IsContentUpload(roundtripManager.RequestBatch, out var isPartial, out var isMrt))
							{
								if (isPartial)
								{
									SPFile.WriteFileActivityLog(spFile, "FileSyncUploadedPartial", null, null, null, machineId, domainGuid);
								}
								else
								{
									SPFile.WriteFileActivityLog(spFile, "FileSyncUploadedFull", null, null, null, machineId, domainGuid);
								}
							}
							else if (EventLogInfo.IsContentDownload(roundtripManager.RequestBatch, out isPartial, out isMrt))
							{
								if (isPartial)
								{
									SPFile.WriteFileActivityLog(spFile, "FileSyncDownloadedPartial", null, null, null, machineId, domainGuid);
								}
								else
								{
									SPFile.WriteFileActivityLog(spFile, "FileSyncDownloadedFull", null, null, null, machineId, domainGuid);
								}
							}
							else
							{
								ULS.SendTraceTag(7996958u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Unexpected, "MSOSync occurred that wasn't a content file upload or download. See other logged info for details.");
							}
						}
						roundtripManager.Execute();
					}
				}
				catch (UnauthorizedAccessException ex3)
				{
					error = new Error(ErrorValue.FileUnauthorizedAccess, ex3.Message);
					interceptLogWriters?.WriteMessage(new LogParams(Log.Tag.Host, Log.Level.Verbose), $"Request execution threw exception: {ex3}. Stack: {ex3.StackTrace}");
				}
				catch (ErrorException ex4)
				{
					error = ex4.Error;
					interceptLogWriters?.WriteMessage(new LogParams(Log.Tag.Host, Log.Level.Verbose), $"Request execution threw exception: {ex4}. Stack: {ex4.StackTrace}");
				}
				catch (Exception ex5)
				{
					error = new Error(ErrorValue.HighLevelExceptionThrown, ex5.Message);
					interceptLogWriters?.WriteMessage(new LogParams(Log.Tag.Host, Log.Level.Verbose), $"Request execution threw exception: {ex5}. Stack: {ex5.StackTrace}");
				}
				if (error != null)
				{
					roundtripManager.RequestBatch.FailAllIncompleteRequests(error);
				}
				HttpContext current2 = HttpContext.Current;
				if (current2 != null)
				{
					current2.Items["CanaryValidationFailure"] = null;
				}
				if (sPMonitoredScope2 != null && interceptLogWriters != null && interceptLogWriters.IsEnabled(Log.Tag.Host, Log.Level.Info))
				{
					ISupportNameValuePairsSerialization[] source = new ISupportNameValuePairsSerialization[4]
					{
						sPMonitoredScope2.GetMonitor<SPSqlQueryCounter>(),
						sPMonitoredScope2.GetMonitor<SPExecutionTimeCounter>(),
						sPMonitoredScope2.GetMonitor<SPCPUCycleCounter>(),
						sPMonitoredScope2.GetMonitor<SPMemoryCounter>()
					};
					foreach (ISupportNameValuePairsSerialization item in source.Where((ISupportNameValuePairsSerialization x) => x != null))
					{
						interceptLogWriters.WriteCollection(new LogParams(Log.Tag.Host, Log.Level.Info), $"PerfMonitor: {item.Namespace}", item.NameValuePairs.Select((KeyValuePair<string, object> kv) => $"{kv.Key}: {kv.Value}"));
					}
				}
				componentMonitor.Dispose();
				foreach (ComponentMonitorResult result3 in componentMonitorThreadResults.Results)
				{
					roundtripManager.RequestBatch.AddComponentMonitorResult(result3);
				}
				roundtripManager.RequestBatch.AddComponentMonitorResult(new ComponentMonitorResult(ComponentId.Overall, cobaltResourceMonitorImpl.GetAsMetrics()));
				roundtripManager.RequestBatch.GetMetrics<ResourceConsumptionMetrics>(ensureExist: true).SetFromMonitor(cobaltResourceMonitorImpl);
				DiagnosticRoundtripOption diagnosticRoundtripOption2 = roundtripManager.RequestBatch.RoundtripOptions.OptionOrNull<DiagnosticRoundtripOption>();
				if (diagnosticRoundtripOption2 != null && diagnosticRoundtripOption2.Input != null && diagnosticRoundtripOption2.Input.GetTelemetryInfo)
				{
					diagnosticRoundtripOption2.Output.TelemetryInfo = new RequestBatchTelemetry(roundtripManager.RequestBatch);
				}
				roundtripManager.Finished(error);
				roundtripManager.RequestBatch.GetMetrics<ResourceConsumptionMetrics>(ensureExist: true).SetFromMonitor(cobaltResourceMonitorImpl);
				AddCanaryHeaderToResponse(current2);
			}
		}
	}

	private static void EnsureFileSupportedByClient(SPFile spFile, RequestBatch requestBatch)
	{
		using (new SPMonitoredScope("EnsureFileSupportedByClient", 50u, new SPSqlQueryCounter(0)))
		{
			if (!GetPropertyValueFromWebApplicationPropertyBag<long>(spFile.ParentFolder.ParentWeb.Site.WebApplication, "MaxFileSizeLimitForODCDownload", out var propertyValue))
			{
				propertyValue = 2147483648L;
			}
			if (requestBatch.CoreRoundtripOption.Input.UserAgent.Client == UserAgentClient.Known.MsoSync && requestBatch.Requests.OfType<QueryChangesRequest>().Any() && spFile.Exists && spFile.Length > propertyValue)
			{
				ULS.SendTraceTag(6297609u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.Medium, "EnsureFileSupportedByClient: Thnowing Cobalt Error FileTooLarge because the call has user agent {0} and file size {1} > {2}, is not supported by the client.", requestBatch.CoreRoundtripOption.Input.UserAgent.Client, spFile.Length, propertyValue);
				throw new ErrorException(new Error(ErrorValue.FileTooLarge));
			}
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal static Stream ExecuteCellStorageBinaryRequest(SPFile spfile, bool fileExists, Stream request, ref Guid partitionID, string userName, long nTimeout, bool coldOnly)
	{
		Stream result = null;
		bool flag = false;
		bool flag2 = false;
		string text = null;
		bool flag3 = false;
		string text2 = null;
		string text3 = null;
		string text4 = null;
		long num = 2L;
		string text5 = null;
		bool flag4 = false;
		bool flag5 = true;
		bool alwaysCloneStream = true;
		int piBinaryReqCountQuota = 1000;
		using (new SPMonitoredScope("Cobalt: ExecuteCellStorageBinaryRequest", 120000u, new SPSqlQueryCounter()))
		{
			if (spfile == null)
			{
				throw new ArgumentNullException("spfile");
			}
			if (request == null)
			{
				throw new ArgumentNullException("request");
			}
			int coauthoringVersionPeriod = spfile.Web.Site.WebApplication.WebService.CoauthoringVersionPeriod;
			string strB = (fileExists ? ((string)spfile.Properties["vti_modifiedby"]) : null);
			bool flag6 = spfile.Web.CurrentUser != null && 0 != string.Compare(spfile.Web.CurrentUser.LoginName, strB, StringComparison.OrdinalIgnoreCase);
			bool pfWriteOccured = false;
			Guid pguidFileID = Guid.Empty;
			if (fileExists)
			{
				pguidFileID = spfile.UniqueId;
			}
			if (ULS.ShouldTrace(ULSCat.msoulscat_Csi_General, ULSTraceLevel.VerboseEx))
			{
				if (spfile.PropertiesInitialized)
				{
					spfile.SendTrace(ULSCat.msoulscat_Csi_General, ULSTraceLevel.Verbose);
				}
				ULS.SendTraceTag(1715040623u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.VerboseEx, "ExecuteCellStorage: Coalesce={0}, PartitionId={1}, NewUser={2}, CoauthVerPer={3}, FileExists={4}, UserName={5}", flag, partitionID, flag6, coauthoringVersionPeriod, fileExists, userName);
				ULS.SendTraceTag(1715040624u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.VerboseEx, "ExecuteCellStorage: ETagMatching={0}, ContentChangeUnit={1}, ClientFileId={2}, BypassSchemaId={3}, LockType={4}, LockId={5}", text, text2, text3, text4, num, text5);
				ULS.SendTraceTag(1715040625u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.VerboseEx, "ExecuteCellStorage: LockTimeout={0}, CreateParentFolder={1}, FileId={2}", nTimeout, flag4, pguidFileID);
			}
			HttpContext current = HttpContext.Current;
			if (current != null)
			{
				if (flag5)
				{
					current.Items["CellStorageCaller"] = "Cobalt";
				}
				else
				{
					current.Items["CellStorageCaller"] = "WAC";
				}
			}
			bool flag7 = true;
			if (csiSandboxCreationFails)
			{
				ULS.SendTraceTag(873984u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.Verbose, "csi server sandbox creation failed before. Don't use csi server sandboxing.");
				flag7 = false;
			}
			else
			{
				flag7 = CsiServerSandbox.ReadRegistryIntValue("UseCsiSandbox", 1) != 0;
			}
			string pbstrEtagReturn = null;
			bool pfAllRequestSucceeded = false;
			int pHRESULTCoalesce = 0;
			string pbstrCoalesceErrorMessage = null;
			bool pfContainsHotboxData = false;
			bool pfHaveOnlyDemotionChanges = false;
			if (flag7)
			{
				ULS.SendTraceTag(873985u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.Verbose, "Will use csi server sandbox.");
				CsiServerSandbox csiServerSandbox = null;
				try
				{
					try
					{
						csiServerSandbox = CsiServerSandboxManager.Instance.GetCsiServerSandbox();
					}
					catch (Win32Exception ex)
					{
						csiSandboxCreationFails = true;
						flag7 = false;
						ULS.SendTraceTag(873986u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.Monitorable, "csi server sandbox creation throw exception: {0}", ex);
					}
					if (flag7)
					{
						ExecuteCellStorageBinaryRequestParameters executeCellStorageBinaryRequestParameters = new ExecuteCellStorageBinaryRequestParameters();
						executeCellStorageBinaryRequestParameters.spfile = spfile;
						executeCellStorageBinaryRequestParameters.request = request;
						executeCellStorageBinaryRequestParameters.coalesce = flag;
						executeCellStorageBinaryRequestParameters.partitionID = partitionID;
						executeCellStorageBinaryRequestParameters.userName = userName;
						executeCellStorageBinaryRequestParameters.coauthVersioning = flag2;
						executeCellStorageBinaryRequestParameters.etagMatching = text;
						executeCellStorageBinaryRequestParameters.fExpectNoFileExists = flag3;
						executeCellStorageBinaryRequestParameters.contentChangeUnit = text2;
						executeCellStorageBinaryRequestParameters.clientFileID = text3;
						executeCellStorageBinaryRequestParameters.bypassSchemaID = text4;
						executeCellStorageBinaryRequestParameters.nLockType = num;
						executeCellStorageBinaryRequestParameters.lockID = text5;
						executeCellStorageBinaryRequestParameters.nTimeout = nTimeout;
						executeCellStorageBinaryRequestParameters.createParentFolder = flag4;
						executeCellStorageBinaryRequestParameters.coldOnly = coldOnly;
						executeCellStorageBinaryRequestParameters.fNewUser = flag6;
						executeCellStorageBinaryRequestParameters.coauthVersioningPeriod = coauthoringVersionPeriod;
						executeCellStorageBinaryRequestParameters.fileExists = fileExists;
						executeCellStorageBinaryRequestParameters.fileID = pguidFileID;
						executeCellStorageBinaryRequestParameters.correlationID = ULS.CorrelationGet();
						executeCellStorageBinaryRequestParameters.binaryReqCountQuota = piBinaryReqCountQuota;
						PerformSandboxOperation(csiServerSandbox.Communicator, executeCellStorageBinaryRequestParameters);
						partitionID = executeCellStorageBinaryRequestParameters.partitionID;
						pbstrEtagReturn = executeCellStorageBinaryRequestParameters.etagReturn;
						pfAllRequestSucceeded = executeCellStorageBinaryRequestParameters.allRequestSucceeded;
						pHRESULTCoalesce = executeCellStorageBinaryRequestParameters.coalesceHRESULT;
						pbstrCoalesceErrorMessage = executeCellStorageBinaryRequestParameters.coalesceErrorMessage;
						pfWriteOccured = executeCellStorageBinaryRequestParameters.fWriteOccured;
						pfContainsHotboxData = executeCellStorageBinaryRequestParameters.containHotboxData;
						pfHaveOnlyDemotionChanges = executeCellStorageBinaryRequestParameters.haveOnlyDemotionChanges;
						piBinaryReqCountQuota = executeCellStorageBinaryRequestParameters.binaryReqCountQuota;
						result = executeCellStorageBinaryRequestParameters.responseStream;
					}
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(873987u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.Monitorable, "csi server sandbox work throw exception: {0}", ex2);
					throw;
				}
				finally
				{
					if (csiServerSandbox != null)
					{
						CsiServerSandboxManager.Instance.ReleaseCsiServerSandbox(csiServerSandbox);
					}
				}
				ULS.SendTraceTag(873988u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.Verbose, "csi server sandbox work finished.");
			}
			if (!flag7)
			{
				ULS.SendTraceTag(873989u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.Verbose, "Will not use csi server sandbox.");
				IStreamBridge csistmb = spfile.Web.Request.ExecuteCellStorageBinaryRequest(spfile.Web.Url, spfile.Url, new SPServerStorageBridge(spfile), new SPCsiStreamBridge(request, closeStream: false), Convert.ToInt32(flag), ref partitionID, Convert.ToInt32(flag6), coauthoringVersionPeriod, Convert.ToInt32(fileExists), Convert.ToInt32(flag2), userName, text, Convert.ToInt32(flag3), text2, text3, text4, (int)num, text5, (int)nTimeout, Convert.ToInt32(flag4), Convert.ToInt32(coldOnly), ref pguidFileID, out pbstrEtagReturn, out pfAllRequestSucceeded, out pHRESULTCoalesce, out pbstrCoalesceErrorMessage, out pfWriteOccured, out pfContainsHotboxData, out pfHaveOnlyDemotionChanges, out piBinaryReqCountQuota);
				result = SPStreamOnCsiStreamBridge.GetStream(csistmb, alwaysCloneStream);
			}
			if (!flag && pfWriteOccured && (spfile.EffectiveAuditMask & SPAuditMaskType.Update) != SPAuditMaskType.None)
			{
				spfile.Item?.Audit.WriteAuditEvent(SPAuditEventType.FileFragmentWrite, "Client File Access", "");
			}
			if (ULS.ShouldTrace(ULSCat.msoulscat_Csi_General, ULSTraceLevel.VerboseEx))
			{
				if (spfile.PropertiesInitialized)
				{
					spfile.SendTrace(ULSCat.msoulscat_Csi_General, ULSTraceLevel.VerboseEx);
				}
				ULS.SendTraceTag(1715040626u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.VerboseEx, "ExecuteCellStorage Return: ETag={0}, Success={1}, CoalesceHR={2}, CoalesceError={3}, Write={4}", pbstrEtagReturn, pfAllRequestSucceeded, pHRESULTCoalesce, pbstrCoalesceErrorMessage, pfWriteOccured);
			}
			return result;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool HasSharedAccess(Guid id)
	{
		return CoauthTransitionTable.Current?.IsDocIdInTransitionTable(id) ?? true;
	}

	public static bool CheckForCustomToolpane(string pagePath)
	{
		bool result = false;
		if (pagePath != null)
		{
			result = pagePath.IndexOf("/_layouts/", StringComparison.OrdinalIgnoreCase) != -1 && pagePath.EndsWith("/ToolPane.aspx", StringComparison.OrdinalIgnoreCase);
		}
		return result;
	}

	[Obsolete("Use ExecuteCobaltRequest with the appropriate partition parameter.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void AddCellStoragePartition(SPContentDatabase database, string partitionId)
	{
	}

	/// <param name="credentialFlags"></param>
	[Obsolete("Use SPUtility.EnsureAuthentication instead")]
	public static void EnsureSessionCredentials(SPSessionCredentialsFlags credentialFlags)
	{
		if (SPSessionCredentialsFlags.RequireAuthentication == (credentialFlags & SPSessionCredentialsFlags.RequireAuthentication))
		{
			SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
			EnsureAuthentication(contextWeb);
		}
	}

	internal static void CacheThreadIdentity()
	{
		string value = null;
		try
		{
			if (Thread.CurrentPrincipal != null)
			{
				IIdentity identity = Thread.CurrentPrincipal.Identity;
				if (identity.IsAuthenticated)
				{
					value = ((!(identity is IClaimsIdentity identity2)) ? identity.Name : SPClaimProviderManager.Local.GetUserIdentifierEncodedClaim(identity2));
					if (identity is WindowsIdentity windowsIdentity)
					{
						SPThreadContext.Items["SPThreadContext.WindowsId"] = windowsIdentity.User.Value;
					}
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1731604584u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "Exception fetching current thread user in SPUtility.CacheClaimsIdentity: {0}", ex.Message);
		}
		SPThreadContext.Items["SPThreadContext.UserLogin"] = value;
	}

	internal static string GetCurrentThreadUserLogin()
	{
		return GetCurrentThreadUserLogin(fFallbackToEnv: false);
	}

	internal static string GetCurrentThreadUserLogin(bool fFallbackToEnv)
	{
		string text = SPThreadContext.Items["SPThreadContext.UserLogin"] as string;
		if (string.IsNullOrEmpty(text))
		{
			CacheThreadIdentity();
			text = SPThreadContext.Items["SPThreadContext.UserLogin"] as string;
		}
		if (string.IsNullOrEmpty(text) && fFallbackToEnv)
		{
			text = Environment.UserDomainName + "\\" + Environment.UserName;
			SPThreadContext.Items["SPThreadContext.UserLogin"] = text;
		}
		return text;
	}

	internal static SPSecurity.IdentityLoggingInfo GetCurrentThreadUserLoggingInfo()
	{
		SPSecurity.IdentityLoggingInfo result = new SPSecurity.IdentityLoggingInfo
		{
			Name = GetCurrentThreadUserLogin()
		};
		if (!string.IsNullOrEmpty(result.Name))
		{
			result.Sid = SPThreadContext.Items["SPThreadContext.WindowsId"] as string;
		}
		return result;
	}

	[SubsetCallableIncludeInternalMember]
	internal static byte Hex(char ch)
	{
		switch (ch)
		{
		case '0':
			return 0;
		case '1':
			return 1;
		case '2':
			return 2;
		case '3':
			return 3;
		case '4':
			return 4;
		case '5':
			return 5;
		case '6':
			return 6;
		case '7':
			return 7;
		case '8':
			return 8;
		case '9':
			return 9;
		case 'A':
		case 'a':
			return 10;
		case 'B':
		case 'b':
			return 11;
		case 'C':
		case 'c':
			return 12;
		case 'D':
		case 'd':
			return 13;
		case 'E':
		case 'e':
			return 14;
		case 'F':
		case 'f':
			return 15;
		default:
			throw new ArgumentException();
		}
	}

	/// <param name="cbSize"></param>
	public static string FormatSize(long cbSize)
	{
		if (cbSize > 1024)
		{
			double num;
			if (cbSize > 1073741824)
			{
				num = Math.Round(Convert.ToDouble(cbSize) / 1073741824.0, 1);
				return SPResource.GetString("FileSizeGB", num.ToString());
			}
			if (cbSize > 1048576)
			{
				num = Math.Round(Convert.ToDouble(cbSize) / 1048576.0, 1);
				return SPResource.GetString("FileSizeMB", num.ToString());
			}
			num = Math.Round(Convert.ToDouble(cbSize) / 1024.0, 1);
			return SPResource.GetString("FileSizeKB", num.ToString());
		}
		if (cbSize > 0)
		{
			return SPResource.GetString("FileSizeSmall");
		}
		return SPResource.GetString("FileSizeKB", "0");
	}

	internal static bool InvalidLengthForDocumentLibrary(SPList parentList, string text)
	{
		if (parentList != null && parentList.BaseType == SPBaseType.DocumentLibrary && text != null)
		{
			return (long)text.Length > 255L;
		}
		return false;
	}

	internal static bool IsEmptyRichText(string text)
	{
		if (string.IsNullOrEmpty(text))
		{
			return true;
		}
		bool flag = false;
		for (int i = 0; i < text.Length; i++)
		{
			if (flag)
			{
				if (text[i] == '>')
				{
					flag = false;
				}
			}
			else if (text[i] == '<')
			{
				if (string.CompareOrdinal(text, i, "<IMG ", 0, "<IMG ".Length) == 0 || string.CompareOrdinal(text, i, "<img ", 0, "<img ".Length) == 0)
				{
					return false;
				}
				flag = true;
			}
			else
			{
				if (char.IsWhiteSpace(text[i]))
				{
					continue;
				}
				if (string.CompareOrdinal(text, i, "&nbsp;", 0, "&nbsp;".Length) == 0)
				{
					i += "&nbsp;".Length - 1;
					continue;
				}
				UnicodeCategory unicodeCategory = CharUnicodeInfo.GetUnicodeCategory(text, i);
				if (unicodeCategory != UnicodeCategory.Format && unicodeCategory != UnicodeCategory.Control)
				{
					return false;
				}
			}
		}
		return true;
	}

	internal static void CharsOfByte(byte b, StringBuilder sb)
	{
		sb.Append(s_mphex2ch[b >> 4]);
		sb.Append(s_mphex2ch[b & 0xF]);
	}

	internal static bool IsValidLeafName(string str)
	{
		if (str.Length > SPGlobal.MAX_LEAFNAME_LENGTH)
		{
			return false;
		}
		return str == Path.GetFileName(str);
	}

	internal static string SanitizeFilenameAndTruncate(string name, string truncationIndicator, int maxLength)
	{
		StringBuilder stringBuilder = new StringBuilder(maxLength);
		bool flag = false;
		bool flag2 = false;
		bool flag3 = false;
		int length = 0;
		name = name.Trim();
		for (int i = 0; i < name.Length; i++)
		{
			if (stringBuilder.Length >= maxLength)
			{
				flag = true;
				break;
			}
			flag3 = name[i] == '.';
			bool flag4 = flag3 || name[i] == ' ';
			if ((stringBuilder.Length != 0 || !flag4) && SPUtilityInternal.IsLegalCharInUrl(name[i], fAllowSlash: false) && (!flag2 || !flag3))
			{
				stringBuilder.Append(name[i]);
				flag2 = flag3;
				if (!flag4)
				{
					length = stringBuilder.Length;
				}
			}
		}
		stringBuilder.Length = length;
		if (flag && truncationIndicator.Length < maxLength)
		{
			if (stringBuilder.Length > maxLength - truncationIndicator.Length)
			{
				stringBuilder.Length = maxLength - truncationIndicator.Length;
			}
			stringBuilder.Append(truncationIndicator);
		}
		return stringBuilder.ToString();
	}

	private static string SanitizeFileExtension(string extension, string truncationIndicator, int maxLength)
	{
		if (string.IsNullOrEmpty(extension))
		{
			return string.Empty;
		}
		return "." + SanitizeFilenameAndTruncate(extension, truncationIndicator, maxLength - 1);
	}

	private static void SanitizeFilenameAndTruncateCore(string basename, string extension, int maxLeafLength, string truncationIndicator, out string newBasename, out string newExtension)
	{
		newExtension = SanitizeFileExtension(extension, truncationIndicator, maxLeafLength - 1 - truncationIndicator.Length);
		newBasename = SanitizeFilenameAndTruncate(basename, truncationIndicator, maxLeafLength - extension.Length);
		if (string.IsNullOrEmpty(newBasename))
		{
			newBasename = Guid.NewGuid().ToString();
		}
	}

	internal static void SanitizeFilenameWithExtension(string basename, string extension, int maximumLength, out string newBasename, out string newExtension)
	{
		string truncationIndicator = SPResource.GetString("FileNameTruncationIndicator");
		SanitizeFilenameAndTruncateCore(basename, extension, maximumLength, truncationIndicator, out newBasename, out newExtension);
	}

	internal static void PrepareRandomizedFilename(string basename, string extension, int maxLeafLength, string truncationIndicator, out string newBasename, out string newExtension, out string randomChars)
	{
		int length = truncationIndicator.Length;
		string text = " " + (new Random().Next(9000) + 1000).ToString(CultureInfo.InvariantCulture);
		extension = SanitizeFileExtension(extension, truncationIndicator, maxLeafLength - text.Length - 1 - length);
		int num = maxLeafLength - text.Length - extension.Length;
		if (basename.Length > num)
		{
			basename = SanitizeFilenameAndTruncate(basename, truncationIndicator, num);
		}
		newBasename = basename;
		newExtension = extension;
		randomChars = text;
	}

	internal static T AddUniqueFile<T>(string basename, string extension, int maximumFilenameLength, AddFileDelegate<T> AddFile)
	{
		string text = SPResource.GetString("FileNameTruncationIndicator");
		SanitizeFilenameAndTruncateCore(basename, extension, maximumFilenameLength, text, out basename, out extension);
		try
		{
			return AddFile(basename + extension);
		}
		catch (SPException ex)
		{
			if (ex.ErrorCode != -2130245363 && ex.ErrorCode != -2130245374 && ex.ErrorCode != -2130575305)
			{
				if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose))
				{
					ULS.SendTraceTag(1714975073u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "AddUniqueFile failed to create a file or folder.\nFilename: {0}\nErrorcode: {1}", basename + extension, ex.ErrorCode);
				}
				throw;
			}
			PrepareRandomizedFilename(basename, extension, maximumFilenameLength, text, out basename, out extension, out var randomChars);
			try
			{
				return AddFile(basename + randomChars + extension);
			}
			catch (SPException ex2)
			{
				if (ex2.ErrorCode != -2130245363 && ex2.ErrorCode != -2130245374 && ex2.ErrorCode != -2130575305)
				{
					if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose))
					{
						ULS.SendTraceTag(1714975074u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "AddUniqueFile failed to create a file or folder on a second attempt.\nFilename: {0}\nErrorcode: {1}", basename + extension, ex2.ErrorCode);
					}
					throw;
				}
				int length = text.Length;
				string text2 = " " + Guid.NewGuid().ToString();
				extension = SanitizeFileExtension(extension, text, maximumFilenameLength - text2.Length - 1 - length);
				int num = maximumFilenameLength - text2.Length - extension.Length;
				if (basename.Length > num)
				{
					basename = SanitizeFilenameAndTruncate(basename, text, num);
				}
				return AddFile(basename + text2 + extension);
			}
		}
	}

	/// <param name="items"></param>
	/// <param name="title"></param>
	public static SPListItem CreateNewDiscussion(SPListItemCollection items, string title)
	{
		ULS.SendTraceTag(3465315u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPUtility.CreateNewDiscussion: begin");
		if (items == null)
		{
			ULS.SendTraceTag(3465344u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPUtility.CreateNewDiscussion: items is null");
			throw new ArgumentNullException("items");
		}
		SPList list = items.List;
		SPListItem sPListItem = items.Add(list.RootFolder.ServerRelativeUrl, SPFileSystemObjectType.Folder);
		PrepareNewDiscussionItem(sPListItem, title);
		ULS.SendTraceTag(3465345u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPUtility.CreateNewDiscussion: success");
		return sPListItem;
	}

	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public static SPListItem CreateNewDiscussion(SPList list, string title)
	{
		ULS.SendTraceTag(3465346u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPUtility.CreateNewDiscussion: begin");
		if (list == null)
		{
			ULS.SendTraceTag(3465347u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPUtility.CreateNewDiscussion: list is null");
			throw new ArgumentNullException("list");
		}
		SPListItem sPListItem = list.AddItem(list.RootFolder.ServerRelativeUrl, SPFileSystemObjectType.Folder);
		PrepareNewDiscussionItem(sPListItem, title);
		ULS.SendTraceTag(3465348u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPUtility.CreateNewDiscussion: success");
		return sPListItem;
	}

	[ClientCallableMethod(Name = "CreateNewDiscussionItem", ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static SPListItem CreateNewDiscussion_Client(Guid listId, string title)
	{
		SPWeb web = SPContext.Current.Web;
		SPList listById = web.Lists.GetListById(listId, bThrowException: false);
		return CreateNewDiscussion(listById, title);
	}

	internal static void PrepareNewDiscussionItem(SPListItem item, string title)
	{
		SPList parentList = item.ParentList;
		item["Title"] = title;
		SPContentTypeId directChildContentType = parentList.GetDirectChildContentType(SPBuiltInContentTypeId.Discussion);
		item["ContentType"] = parentList.ContentTypes[directChildContentType].Name;
		item["ThreadIndex"] = CreateThreadIndex(null, parentList.ParentWeb.ServerNow);
		item["MessageId"] = GenerateMessageId();
		item.SetAsDiscussionRoot();
	}

	/// <param name="parent"></param>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public static SPListItem CreateNewDiscussionReply(SPListItem parent)
	{
		ULS.SendTraceTag(3465349u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPUtility.CreateNewDiscussionReply: begin");
		if (parent == null || parent.ListItems == null)
		{
			ULS.SendTraceTag(3465350u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPUtility.CreateNewDiscussionReply: parent is null, or parent's ListItems is null");
			throw new ArgumentNullException();
		}
		SPList parentList = parent.ParentList;
		string text = (string)parent["ThreadIndex"];
		if (string.IsNullOrEmpty(text))
		{
			text = (string)(parent["ThreadIndex"] = CreateThreadIndex(null, parentList.ParentWeb.ServerNow));
			parent.Update();
		}
		bool flag = parent.FileSystemObjectType == SPFileSystemObjectType.Folder;
		string text3 = parent["FileRef"].ToString();
		SPListItem sPListItem;
		if (flag)
		{
			sPListItem = parent.ListItems.Add(text3, SPFileSystemObjectType.File);
			sPListItem["ParentFolderId"] = parent.ID;
		}
		else
		{
			sPListItem = parent.ListItems.Add("/" + GetUrlDirectory(text3), SPFileSystemObjectType.File);
			sPListItem["ParentFolderId"] = parent["ParentFolderId"];
		}
		SPContentTypeId directChildContentType = parentList.GetDirectChildContentType(SPBuiltInContentTypeId.Message);
		SPContentType sPContentType = parentList.ContentTypes[directChildContentType];
		SPField fieldByInternalName = sPListItem.Fields.GetFieldByInternalName("ParentItemEditor", bThrowException: false);
		SPField fieldByInternalName2 = sPListItem.Fields.GetFieldByInternalName("ParentItemID", bThrowException: false);
		if (fieldByInternalName != null && parent["Editor"] != null)
		{
			SPFieldUserValue sPFieldUserValue = new SPFieldUserValue(parent.Web, (string)parent["Editor"]);
			if (sPFieldUserValue.LookupId != -1)
			{
				sPListItem[fieldByInternalName.Id] = parent["Editor"];
			}
		}
		if (fieldByInternalName2 != null)
		{
			sPListItem[fieldByInternalName2.Id] = parent.ID;
		}
		sPListItem["ContentType"] = sPContentType.Name;
		sPListItem["MessageId"] = GenerateMessageId();
		sPListItem["ThreadIndex"] = CreateThreadIndex(text, parentList.ParentWeb.ServerNow);
		sPListItem.SetAsDiscussionReply();
		ULS.SendTraceTag(3465351u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPUtility.CreateNewDiscussionReply: success");
		return sPListItem;
	}

	[ClientCallable]
	public static void MarkDiscussionAsFeatured(string listID, string topicIDs)
	{
		ChangeDiscussionFeatured(listID, topicIDs, featured: true);
	}

	[ClientCallable]
	public static void UnmarkDiscussionAsFeatured(string listID, string topicIDs)
	{
		ChangeDiscussionFeatured(listID, topicIDs, featured: false);
	}

	private static void ChangeDiscussionFeatured(string listID, string topicIDs, bool featured)
	{
		if (topicIDs == null)
		{
			throw new ArgumentNullException("topicIDs");
		}
		SPContext current = SPContext.Current;
		if (current == null || current.Web == null)
		{
			return;
		}
		SPWeb web = current.Web;
		if (!web.DoesUserHavePermissions(SPBasePermissions.CancelCheckout))
		{
			return;
		}
		if (!ValidateFormDigest())
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "PageSecurityValidationFailed"));
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(web.Site.ID);
			using SPWeb sPWeb = sPSite.OpenWeb(web.ID);
			SPList sPList = sPWeb.Lists[new Guid(listID)];
			if (sPList != null)
			{
				string[] array = topicIDs.Split(',');
				string[] array2 = array;
				foreach (string s in array2)
				{
					if (!int.TryParse(s, out var result))
					{
						throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "FeaturedDiscussionsInvalidItemId"));
					}
					SPListItem itemById = sPList.GetItemById(result);
					if (itemById["IsFeatured"] == null || (bool)itemById["IsFeatured"] != featured)
					{
						itemById["IsFeatured"] = featured;
						itemById.SystemUpdate();
					}
				}
			}
		});
	}

	/// <param name="wikiList"></param>
	public static string AddDefaultWikiContent(SPList wikiList)
	{
		return AddDefaultWikiContent(wikiList, setWelcomePage: true);
	}

	internal static string AddDefaultWikiContent(SPList wikiList, bool setWelcomePage)
	{
		if (wikiList == null || wikiList.BaseTemplate != SPListTemplateType.WebPageLibrary)
		{
			throw new ArgumentException(SPResource.GetString("OnlyInWikiLibraries"));
		}
		SPFolder rootFolder = wikiList.RootFolder;
		SPFileCollection files = rootFolder.Files;
		SPWeb parentWeb = wikiList.ParentWeb;
		string text = rootFolder.ServerRelativeUrl + "/" + GetLocalizedString("$Resources:core,WikiLibraryHowToUse;.aspx", "core", parentWeb.Language);
		SPFile file = parentWeb.GetFile(text);
		if (!file.Exists)
		{
			file = files.Add(text, SPTemplateFileType.WikiPage);
			SPListItem listItem = file.GetListItem("WikiField");
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("<table id=\"layoutsTable\" style=\"width: 100%;\">");
			stringBuilder.Append("<tbody><tr><td>");
			stringBuilder.Append("<div class=\"ms-rte-layoutszone-outer\" style=\"width:99.9%\">");
			stringBuilder.Append("<div class=\"ms-rte-layoutszone-inner\" style=\"min-height:60px;word-wrap:break-word\">");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part1a;");
			stringBuilder.Append("<br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part1b;");
			stringBuilder.Append("<br /><br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part2a;");
			stringBuilder.Append("<br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part2b;");
			stringBuilder.Append("<br /><br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part3a;");
			stringBuilder.Append("<br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part3b;");
			stringBuilder.Append("<br /><br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part3c;");
			stringBuilder.Append("<br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part3d;");
			stringBuilder.Append("<br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part3e;");
			stringBuilder.Append("<br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part3f;");
			stringBuilder.Append("<br /><br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part3h;");
			stringBuilder.Append("<br /><br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part3i;");
			stringBuilder.Append("<br /><br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part4a;");
			stringBuilder.Append("<br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part4b;");
			stringBuilder.Append("<br />");
			stringBuilder.Append("<ol><li>");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part4c;");
			stringBuilder.Append("<br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part4d;");
			stringBuilder.Append("<br /></li><br /><li>");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part4e;");
			stringBuilder.Append("<br />");
			if (IsCompatibilityLevel15Up)
			{
				stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part4f_15;");
			}
			else
			{
				stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part4f;");
			}
			stringBuilder.Append("</li></ol><br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part5a;");
			stringBuilder.Append("<br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part5b;");
			stringBuilder.Append("<br /><br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part6a;");
			stringBuilder.Append("<br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part6b;");
			stringBuilder.Append("<br /><br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part7a;");
			stringBuilder.Append("<br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part7b;");
			stringBuilder.Append("<br /><br />");
			stringBuilder.Append("<br />");
			stringBuilder.Append("$Resources:core,WikiLibraryHowToUseContent_Part8;");
			stringBuilder.Append("<div></div>");
			stringBuilder.Append("</div></div>");
			stringBuilder.Append("</td></tr></tbody>");
			stringBuilder.Append("</table>");
			stringBuilder.Append("<span id=\"layoutsData\" style=\"display:none\">false,false,1</span>");
			listItem["WikiField"] = GetLocalizedString(stringBuilder.ToString(), "core", parentWeb.Language);
			listItem.UpdateOverwriteVersion();
		}
		string localizedString = GetLocalizedString("$Resources:core,WikiPageHomePageName;.aspx", "core", parentWeb.Language);
		string text2 = rootFolder.ServerRelativeUrl + "/" + localizedString;
		SPFile file2 = parentWeb.GetFile(text2);
		if (!file2.Exists)
		{
			file2 = files.Add(text2, SPTemplateFileType.WikiPage);
			SPListItem listItem2 = file2.GetListItem("WikiField");
			StringBuilder stringBuilder2 = new StringBuilder("<table id=\"layoutsTable\" style=\"width: 100%;\">");
			stringBuilder2.Append("<tbody><tr><td>");
			stringBuilder2.Append("<div class=\"ms-rte-layoutszone-outer\" style=\"width:99.9%\">");
			stringBuilder2.Append("<div class=\"ms-rte-layoutszone-inner\" style=\"min-height:60px;word-wrap:break-word\">");
			stringBuilder2.Append(string.Format(CultureInfo.CurrentCulture, GetLocalizedString("$Resources:core,WikiLibraryHomeContent;", "core", parentWeb.Language), new object[1] { GetLocalizedString("$Resources:core,WikiLibraryHowToUse;", "core", parentWeb.Language) }));
			stringBuilder2.Append("</div></div>");
			stringBuilder2.Append("</td></tr></tbody>");
			stringBuilder2.Append("</table>");
			stringBuilder2.Append("<span id=\"layoutsData\" style=\"display:none\">false,false,1</span>");
			listItem2["WikiField"] = stringBuilder2.ToString();
			listItem2.UpdateOverwriteVersion();
		}
		if (setWelcomePage)
		{
			rootFolder.WelcomePage = localizedString;
			rootFolder.Update();
		}
		return parentWeb.GetServerRelativeUrlFromUrl(text2, includeQueryString: true, canonicalizeUrl: false);
	}

	internal static bool ValidateWikiPageName(string serverRelativeUrl, string pageName, SPWeb web, out string errorMessage)
	{
		if (serverRelativeUrl == null)
		{
			throw new ArgumentNullException("serverRelativeUrl");
		}
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (serverRelativeUrl.Length == 0 || serverRelativeUrl[0] != '/')
		{
			throw new ArgumentOutOfRangeException("serverRelativeUrl");
		}
		int num = serverRelativeUrl.LastIndexOf('.');
		string text = "";
		if (num != -1)
		{
			text = serverRelativeUrl.Substring(num);
		}
		string text2 = pageName + text;
		if (string.IsNullOrEmpty(pageName))
		{
			errorMessage = SPResource.GetString("MissingRequiredField");
			return false;
		}
		if (!SPUrlUtility.IsLegalFileName(text2))
		{
			errorMessage = SPResource.GetString("CreateWebPageInvalidName", text2);
			return false;
		}
		if (web.GetFile(serverRelativeUrl).Exists)
		{
			errorMessage = SPResource.GetString("CreateWebPageDuplicateTitle");
			return false;
		}
		errorMessage = null;
		return true;
	}

	public static SPFile CreateNewWikiPage(SPList wikiList, string url)
	{
		if (wikiList == null)
		{
			throw new ArgumentException();
		}
		SPWeb parentWeb = wikiList.ParentWeb;
		string serverRelativeUrlFromUrl = parentWeb.GetServerRelativeUrlFromUrl(url);
		CreateParentFoldersForFile(wikiList, url, createAsListItem: false);
		SPFileCollection files = wikiList.RootFolder.Files;
		return files.Add(serverRelativeUrlFromUrl, SPTemplateFileType.WikiPage);
	}

	public static void CreateParentFoldersForFile(SPList list, string url, bool createAsListItem)
	{
		if (list == null)
		{
			throw new ArgumentException();
		}
		SPWeb parentWeb = list.ParentWeb;
		string text = parentWeb.GetServerRelativeUrlFromUrl(url);
		string serverRelativeUrl = list.RootFolder.ServerRelativeUrl;
		if (!text.StartsWith(serverRelativeUrl, StringComparison.OrdinalIgnoreCase))
		{
			throw new ArgumentException();
		}
		int num = text.IndexOf('?');
		if (num >= 0)
		{
			text = text.Substring(0, num);
		}
		Microsoft.SharePoint.WebPartPages.Utility.SplitUrl(text, out var dirName, out var _);
		dirName = '/' + dirName;
		if (dirName.Length <= serverRelativeUrl.Length)
		{
			return;
		}
		ArrayList arrayList = new ArrayList();
		string text2 = dirName;
		SPFolder sPFolder = null;
		while (true)
		{
			sPFolder = parentWeb.GetFolder(text2);
			if (sPFolder.Exists)
			{
				break;
			}
			Microsoft.SharePoint.WebPartPages.Utility.SplitUrl(text2, out var dirName2, out var leafName2);
			text2 = '/' + dirName2;
			arrayList.Add(leafName2);
		}
		for (int num2 = arrayList.Count - 1; num2 >= 0; num2--)
		{
			string text3 = arrayList[num2].ToString();
			if (createAsListItem)
			{
				SPListItemCollection sPListItemCollection = ((string.Compare(text2, serverRelativeUrl, StringComparison.InvariantCultureIgnoreCase) != 0) ? sPFolder.Item.ListItems : list.GetItems(SPQuery.TrivialQuery));
				SPListItem sPListItem = sPListItemCollection.Add(text2, SPFileSystemObjectType.Folder, text3);
				sPListItem["Title"] = text3;
				sPListItem.Update();
				sPFolder = sPListItem.Folder;
				text2 = text2 + '/' + text3;
			}
			else
			{
				text2 = text2 + '/' + text3;
				sPFolder = sPFolder.SubFolders.Add(text2);
			}
		}
	}

	internal static SPList GetSharedDocumentsList(SPWeb web)
	{
		SPList result = null;
		try
		{
			result = ((web.Site.CompatibilityLevel < 15) ? web.Lists[GetLocalizedString("$Resources:core,shareddocuments_Title;", "core", web.Language)] : web.Lists[GetLocalizedString("$Resources:core,shareddocuments_Title_15;", "core", web.Language)]);
		}
		catch (ArgumentException)
		{
			ULS.SendTraceTag(2447566u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "GetSharedDocumentsList: Shared Documents list was not found.");
		}
		return result;
	}

	private static SPWeb GetWebFromWikiPage(SPFile wikiPage, out SPListItem homeItem)
	{
		if (wikiPage == null)
		{
			throw new ArgumentNullException("wikiPage");
		}
		homeItem = wikiPage.GetListItem("WikiField");
		if (homeItem == null)
		{
			throw new ArgumentException(SPResource.GetString("OnlyInWikiLibraries"));
		}
		SPList parentList = homeItem.ParentList;
		if (parentList == null || parentList.BaseTemplate != SPListTemplateType.WebPageLibrary)
		{
			throw new ArgumentException(SPResource.GetString("OnlyInWikiLibraries"));
		}
		return parentList.ParentWeb;
	}

	internal static string EnsureWikiPageHomePage(SPWeb web, ProvisionWikiPage provisionWikiPage)
	{
		if (web == null)
		{
			throw new SPException(SPResource.GetString("NoWebException"));
		}
		SPList sPList = web.SitePagesLibrary;
		SPList sPList2 = web.SiteAssetsLibrary;
		if (sPList == null)
		{
			sPList = web.Lists.EnsureSitePagesLibrary();
		}
		if (sPList2 == null)
		{
			sPList2 = web.Lists.EnsureSiteAssetsLibrary();
		}
		if (sPList == null || sPList2 == null)
		{
			throw new SPException(SPResource.GetString("ListGone"));
		}
		if (sPList.BaseTemplate != SPListTemplateType.WebPageLibrary)
		{
			throw new SPException(SPResource.GetString("OnlyInWikiLibraries"));
		}
		if (sPList.ParentWeb != web)
		{
			throw new SPException(SPResource.GetString("WikiNotInWebException"));
		}
		bool flag = 0 == sPList.ItemCount;
		string localizedString = GetLocalizedString("$Resources:core,WikiPageHomePageName;", "core", web.Language);
		string text = sPList.RootFolder.ServerRelativeUrl + '/' + localizedString + ".aspx";
		SPFile file = web.GetFile(text);
		if (!file.Exists)
		{
			file = CreateNewWikiPage(sPList, text);
			provisionWikiPage(file);
		}
		else
		{
			ULS.SendTraceTag(2470595u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "[EnsureWikiPageHomePage] " + text + " already exists. Will not create a new one.");
		}
		if (flag)
		{
			AddDefaultWikiContent(sPList, setWelcomePage: false);
		}
		return text;
	}

	internal static string RenderListViewWebPartForWikiPage(SPList list, SPLimitedWebPartManager lwpm, bool bHasFeed)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		if (lwpm == null)
		{
			throw new ArgumentNullException("lwpm");
		}
		SPWebPartManager webPartManager = lwpm.WebPartManager;
		SPWeb web = webPartManager.Web;
		Microsoft.SharePoint.WebPartPages.WebPart webPart = SearchSTS.CreateWebPartFromList(list, web);
		XsltListViewWebPart xsltListViewWebPart = webPart as XsltListViewWebPart;
		Guid viewId;
		string result = RenderWebPartForWikiPage(lwpm, webPart, out viewId);
		if (web.Site.CompatibilityLevel < 15 || !bHasFeed)
		{
			list.Views.SetViewsStateAsDirty();
			SPView view = list.GetView(viewId);
			view.RowLimit = 15u;
			if (web.Site.CompatibilityLevel < 15)
			{
				view.SetToolbarType("Freeform");
			}
			view.Update();
		}
		else
		{
			((IListWebPart)xsltListViewWebPart).ViewId = 50;
			xsltListViewWebPart.ViewGuid = string.Empty;
			webPartManager.SaveChanges(xsltListViewWebPart.StorageKey);
		}
		return result;
	}

	private static string RenderGettingStartedWebpartForWikiPage(SPLimitedWebPartManager lwpm)
	{
		string empty = string.Empty;
		GettingStartedWebPart gettingStartedWebPart = new GettingStartedWebPart();
		gettingStartedWebPart.BaseViewID = "2";
		gettingStartedWebPart.ChromeType = PartChromeType.None;
		gettingStartedWebPart.Title = "$Resources:core,GettingStartedWebPartTitle;";
		Guid viewId;
		return RenderWebPartForWikiPage(lwpm, gettingStartedWebPart, out viewId);
	}

	internal static string RenderWebPartForWikiPage(SPLimitedWebPartManager lwpm, Microsoft.SharePoint.WebPartPages.WebPart webpart, out Guid viewId)
	{
		Guid storageKey = Guid.NewGuid();
		webpart.ID = Microsoft.SharePoint.WebPartPages.Utility.StorageKeyToID(storageKey);
		viewId = lwpm.AddWebPartInternal(webpart, "wpz", 0, throwIfLocked: false);
		string value = storageKey.ToString();
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(WikiPageWebPartSaver.s_wikiWebPartPlaceHolder);
		stringBuilder.Append(value);
		stringBuilder.Append("\" id=\"div_");
		stringBuilder.Append(value);
		stringBuilder.Append("\"></div>\n");
		stringBuilder.Append("  <div class=\"ms-rtestate-read\" id=\"vid_");
		stringBuilder.Append(value);
		stringBuilder.Append("\" style=\"display:none\"></div>\n");
		stringBuilder.Append("</div>\n");
		return stringBuilder.ToString();
	}

	private static string RenderWikiPageHomePageGettingStartedNavItem(string targetUrl, string displayText)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("      <li><a href=\"");
		stringBuilder.Append(SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.UrlPathEncode(targetUrl, allowHashParameter: false)));
		stringBuilder.Append("\">");
		stringBuilder.Append(SPHttpUtility.HtmlEncode(displayText));
		stringBuilder.Append("</a></li>\n");
		return stringBuilder.ToString();
	}

	public static bool ShouldUpdateHomePageWithSiteFeed(SPWeb web)
	{
		int webTemplateId = web.WebTemplateId;
		if (webTemplateId == 1 || webTemplateId == 6115)
		{
			if (web.Provisioned)
			{
				return (string)web.AllProperties["EnableSiteFeedOnHomePage"] == "1";
			}
			return true;
		}
		return false;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void ProvisionWikiPageHomePageWithSiteFeed(SPFile wikiPage, Microsoft.SharePoint.WebPartPages.WebPart siteFeedWebPart)
	{
		SPListItem homeItem;
		SPWeb webFromWikiPage = GetWebFromWikiPage(wikiPage, out homeItem);
		if (webFromWikiPage.Site.CompatibilityLevel < 15)
		{
			ULS.SendTraceTag(2447567u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "ProvisionWikiPageHomePageWithSiteFeed: skipping home page update since this is a v14 web.");
			return;
		}
		SPList sharedDocumentsList = GetSharedDocumentsList(webFromWikiPage);
		if (sharedDocumentsList == null)
		{
			ULS.SendTraceTag(2447568u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "ProvisionWikiPageHomePageWithSiteFeed: skipping home page update since Shared Documents list was not found.");
			return;
		}
		int num = 0;
		int num2 = 3;
		string[] array = new string[num2];
		using (SPLimitedWebPartManager sPLimitedWebPartManager = wikiPage.GetLimitedWebPartManager(PersonalizationScope.Shared))
		{
			List<System.Web.UI.WebControls.WebParts.WebPart> list = new List<System.Web.UI.WebControls.WebParts.WebPart>(sPLimitedWebPartManager.WebParts.Count);
			foreach (System.Web.UI.WebControls.WebParts.WebPart webPart in sPLimitedWebPartManager.WebParts)
			{
				list.Add(webPart);
			}
			foreach (System.Web.UI.WebControls.WebParts.WebPart item in list)
			{
				sPLimitedWebPartManager.DeleteWebPart(item);
			}
			array[num] = RenderGettingStartedWebpartForWikiPage(sPLimitedWebPartManager);
			int num3 = num + 1;
			int num4 = num + 2;
			array[num3] = RenderWebPartForWikiPage(sPLimitedWebPartManager, siteFeedWebPart, out var _);
			array[num4] = RenderListViewWebPartForWikiPage(sharedDocumentsList, sPLimitedWebPartManager, bHasFeed: true);
		}
		StringBuilder stringBuilder = new StringBuilder();
		StringBuilder stringBuilder2 = new StringBuilder();
		StringBuilder stringBuilder3 = new StringBuilder();
		string text = "<div class=\"ms-rte-layoutszone-outer\" style=\"width:100%\"><div class=\"ms-rte-layoutszone-inner\" style=\"word-wrap:break-word;margin:0px;border:0px;\"";
		string text2 = "</div></div>";
		string text3 = "49.95%";
		string text4 = "2";
		stringBuilder2.Append("\r\n            <td colspan=\"" + text4 + "\">" + text + array[0] + text2 + "</td>");
		stringBuilder3.Append("\r\n            <td style=\"width:" + text3 + "\">" + text + array[1] + text2 + "</td>");
		stringBuilder3.Append("\r\n            <td class=\"ms-wiki-columnSpacing\" style=\"width:" + text3 + "\">" + text + array[2] + text2 + "</td>");
		stringBuilder.Append("\r\n            <table id=\"layoutsTable\" style=\"width: 100%\">\r\n                <tbody>\r\n                    <tr style=\"vertical-align:top\">" + stringBuilder2.ToString() + "\r\n                    </tr>\r\n                    <tr style=\"vertical-align:top\">" + stringBuilder3.ToString() + "\r\n                    </tr>\r\n                </tbody>\r\n            </table>\r\n            <span id=\"layoutsData\" style=\"display: none\">true,false," + text4 + "</span>");
		homeItem["WikiField"] = stringBuilder.ToString();
		homeItem.UpdateOverwriteVersion();
	}

	/// <param name="format"></param>
	/// <param name="list"></param>
	/// <param name="bInLowerCase"></param>
	public static string FormatStringWithListType(string format, SPList list, bool bInLowerCase)
	{
		string text;
		switch (list.BaseType)
		{
		case SPBaseType.DocumentLibrary:
		{
			SPListTemplateType baseTemplate = list.BaseTemplate;
			text = ((SPListTemplateType.PictureLibrary != baseTemplate) ? ((SPListTemplateType.XMLForm != baseTemplate) ? ((SPListTemplateType.DataConnectionLibrary != baseTemplate) ? ((SPListTemplateType.ListTemplateCatalog != baseTemplate && SPListTemplateType.SolutionCatalog != baseTemplate && SPListTemplateType.WebTemplateCatalog != baseTemplate && SPListTemplateType.WebPartCatalog != baseTemplate) ? SPResource.GetString(bInLowerCase ? "ReqAccDocumentLibrary" : "ReqAccDocumentLibraryUp") : SPResource.GetString(bInLowerCase ? "ReqAccGallery" : "ReqAccGalleryUp")) : SPResource.GetString(bInLowerCase ? "ReqAccDataConnectionLibrary" : "ReqAccDataConnectionLibraryUp")) : SPResource.GetString(bInLowerCase ? "ReqAccFormLibrary" : "ReqAccFormLibraryUp")) : SPResource.GetString(bInLowerCase ? "ReqAccPictureLibrary" : "ReqAccPictureLibraryUp"));
			break;
		}
		case SPBaseType.DiscussionBoard:
			text = SPResource.GetString(bInLowerCase ? "ReqAccDiscussionBoard" : "ReqAccDiscussionBoardUp");
			break;
		case SPBaseType.Survey:
			text = SPResource.GetString(bInLowerCase ? "ReqAccSurvey" : "ReqAccSurveyUp");
			break;
		case SPBaseType.GenericList:
			if (list.BaseTemplate == SPListTemplateType.DiscussionBoard)
			{
				goto case SPBaseType.DiscussionBoard;
			}
			goto default;
		default:
			text = SPResource.GetString(bInLowerCase ? "ReqAccList" : "ReqAccListUp");
			break;
		}
		return string.Format(CultureInfo.InvariantCulture, format, new object[1] { text });
	}

	/// <param name="format"></param>
	/// <param name="list"></param>
	public static string FormatStringWithListType(string format, SPList list)
	{
		return FormatStringWithListType(format, list, bInLowerCase: true);
	}

	internal static string FormatStringForTextField(string format, string input)
	{
		string text = string.Format(CultureInfo.InvariantCulture, format, new object[1] { input });
		int num = 255;
		if (text.Length > num)
		{
			input = input.Substring(0, input.Length - (text.Length - num));
			text = string.Format(CultureInfo.InvariantCulture, format, new object[1] { input });
		}
		return text;
	}

	internal static string FormatStringForTextField(string format, string input1, string input2)
	{
		string text = string.Format(CultureInfo.InvariantCulture, format, new object[2] { input1, input2 });
		int num = 255;
		if (text.Length > num)
		{
			text = text.Substring(0, num - 3) + "...";
		}
		return text;
	}

	internal static string FormatStringForTextField(string format, string input1, string input2, string input3)
	{
		string text = string.Format(CultureInfo.InvariantCulture, format, new object[3] { input1, input2, input3 });
		int num = 255;
		if (text.Length > num)
		{
			text = text.Substring(0, num - 3) + "...";
		}
		return text;
	}

	internal static bool ViewSelectorMenuCanShowViewOption(SPList list, SPView view, ViewSelectorMenuOptions option)
	{
		if (list == null)
		{
			return false;
		}
		bool flag = list.BaseType == SPBaseType.DocumentLibrary;
		switch (option)
		{
		case ViewSelectorMenuOptions.Repair:
			if (flag && list.DoesUserHavePermissionsForUI(SPBasePermissions.EditListItems))
			{
				Guid fieldId2 = new Guid("{11851948-B05E-41be-9D9F-BC3BF55D1DE3}");
				return list.Fields.GetFieldById(fieldId2, bThrowException: false) != null;
			}
			break;
		case ViewSelectorMenuOptions.Merge:
			if (flag && list.DoesUserHavePermissionsForUI(SPBasePermissions.OpenItems))
			{
				Guid fieldId = new Guid("{086F2B30-460C-4251-B75A-DA88A5B205C1}");
				return list.Fields.GetFieldById(fieldId, bThrowException: false) != null;
			}
			break;
		case ViewSelectorMenuOptions.Create:
		case ViewSelectorMenuOptions.Edit:
		{
			bool flag2 = list.BaseType != SPBaseType.Survey;
			bool flag3 = view != null && view.BaseViewID == "9";
			if (!flag2 || (flag && flag3) || (!list.DoesUserHavePermissionsForUI(SPBasePermissions.ManageLists) && !list.DoesUserHavePermissionsForUI(SPBasePermissions.ManagePersonalViews)))
			{
				break;
			}
			if (option == ViewSelectorMenuOptions.Create)
			{
				return list.BaseTemplate != SPListTemplateType.TextBox;
			}
			bool flag4 = view?.PersonalView ?? false;
			if (!list.DoesUserHavePermissionsForUI(SPBasePermissions.ManageLists))
			{
				if (flag4)
				{
					return list.DoesUserHavePermissionsForUI(SPBasePermissions.ManagePersonalViews);
				}
				return false;
			}
			return true;
		}
		case ViewSelectorMenuOptions.Approve:
			if (list.EnableModeration)
			{
				return list.DoesUserHavePermissionsForUI(SPBasePermissions.ApproveItems);
			}
			return false;
		}
		return false;
	}

	internal static string ServerRelativeUrlForStore(string serverRelativeUrl)
	{
		return serverRelativeUrl.TrimStart(s_rgSlash);
	}

	/// <param name="assm"></param>
	[Obsolete]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void DumpTypes(Assembly assm)
	{
		if (assm == null)
		{
			throw new ArgumentNullException("assm");
		}
		try
		{
			using (SecurityContext.RevertToSelf())
			{
				Type[] types = assm.GetTypes();
				for (int i = 0; i < types.Length; i++)
				{
				}
			}
		}
		catch (Exception)
		{
			throw;
		}
	}

	internal static string XmlGetAttrVal(XmlNode xn, string attr)
	{
		return xn.Attributes[attr]?.Value;
	}

	internal static bool XmlIsAttrTrue(XmlNode xn, string attr)
	{
		XmlAttribute xmlAttribute = xn.Attributes[attr];
		bool result = false;
		if (xmlAttribute != null)
		{
			try
			{
				result = bool.Parse(xmlAttribute.Value);
			}
			catch (ArgumentNullException)
			{
			}
			catch (FormatException)
			{
			}
		}
		return result;
	}

	internal static bool? XmlIsAttrTrueOrNull(XmlNode xn, string attr)
	{
		XmlAttribute xmlAttribute = xn.Attributes[attr];
		bool value = false;
		if (xmlAttribute == null)
		{
			return null;
		}
		try
		{
			value = bool.Parse(xmlAttribute.Value);
		}
		catch (ArgumentNullException)
		{
		}
		catch (FormatException)
		{
		}
		return value;
	}

	internal static bool XmlIsAttrFalse(XmlNode xn, string attr)
	{
		XmlAttribute xmlAttribute = xn.Attributes[attr];
		bool result = false;
		if (xmlAttribute != null)
		{
			try
			{
				result = !bool.Parse(xmlAttribute.Value);
			}
			catch (ArgumentNullException)
			{
			}
			catch (FormatException)
			{
			}
		}
		return result;
	}

	internal static T XmlAttrAsT<T>(XmlNode xn, string attr, T nDefault)
	{
		XmlAttribute xmlAttribute = xn.Attributes[attr];
		T result = nDefault;
		if (xmlAttribute != null)
		{
			try
			{
				result = (T)Convert.ChangeType(xmlAttribute.Value, typeof(T), NumberFormatInfo.InvariantInfo);
			}
			catch (ArgumentNullException)
			{
			}
			catch (FormatException)
			{
			}
			catch (OverflowException)
			{
			}
		}
		return result;
	}

	internal static int XmlAttrAsInt32(XmlNode xn, string attr, int nDefault)
	{
		XmlAttribute xmlAttribute = xn.Attributes[attr];
		int result = nDefault;
		if (xmlAttribute != null)
		{
			try
			{
				result = int.Parse(xmlAttribute.Value, NumberFormatInfo.InvariantInfo);
			}
			catch (ArgumentNullException)
			{
			}
			catch (FormatException)
			{
			}
			catch (OverflowException)
			{
			}
		}
		return result;
	}

	internal static bool XmlAttrAsBool(XmlNode xmlNode, string attributeName)
	{
		XmlAttribute xmlAttribute = xmlNode.Attributes[attributeName];
		if (xmlAttribute != null)
		{
			if (string.Compare(xmlAttribute.Value, bool.TrueString, StringComparison.OrdinalIgnoreCase) == 0)
			{
				return true;
			}
			return false;
		}
		return false;
	}

	internal static SPBasePermissions XmlAttrAsPermissions(XmlNode xn, string attr)
	{
		XmlAttribute xmlAttribute = xn.Attributes[attr];
		SPBasePermissions result = SPBasePermissions.EmptyMask;
		if (xmlAttribute != null)
		{
			try
			{
				result = (SPBasePermissions)Enum.Parse(typeof(SPBasePermissions), xmlAttribute.Value, ignoreCase: true);
			}
			catch (ArgumentNullException)
			{
			}
			catch (ArgumentException)
			{
			}
		}
		return result;
	}

	internal static bool IsNumber(string s)
	{
		if (string.IsNullOrEmpty(s))
		{
			return false;
		}
		bool result = true;
		for (int i = 0; i < s.Length; i++)
		{
			if (!char.IsNumber(s[i]))
			{
				result = false;
				break;
			}
		}
		return result;
	}

	internal static bool IsInstanceID(string rawID)
	{
		if (IsNumber(rawID))
		{
			return false;
		}
		return IsValidStringInput("^\\d+.0.\\d\\d\\d\\d-\\d\\d-\\d\\dT\\d\\d:\\d\\d:\\d\\dZ$", rawID);
	}

	internal static bool IsExceptionID(string rawID)
	{
		if (IsNumber(rawID))
		{
			return false;
		}
		return IsValidStringInput("^\\d+.1.\\d+$", rawID);
	}

	internal static bool IsDeletedExceptionID(string rawID)
	{
		if (IsNumber(rawID))
		{
			return false;
		}
		return IsValidStringInput("^\\d+.2.\\d+$", rawID);
	}

	internal static string GetID(string rawID)
	{
		return GetID(rawID, SPItemIdType.ItemId);
	}

	internal static string GetID(string rawID, SPItemIdType typeId)
	{
		if ((typeId == SPItemIdType.ItemId || typeId == SPItemIdType.MasterSeriesId) && IsNumber(rawID))
		{
			return rawID;
		}
		bool flag = false;
		bool flag2 = false;
		if (IsInstanceID(rawID))
		{
			CreateDateTimeFromISO8601DateTimeString(rawID.Substring(rawID.LastIndexOf('.') + 1));
			flag = true;
		}
		else
		{
			flag2 = IsExceptionID(rawID);
		}
		switch (typeId)
		{
		case SPItemIdType.ItemId:
			if (flag || flag2)
			{
				return rawID.Substring(0, rawID.IndexOf('.'));
			}
			break;
		case SPItemIdType.RecurrenceInstanceId:
			if (flag)
			{
				return rawID;
			}
			if (flag2)
			{
				return rawID.Substring(0, rawID.IndexOf('.'));
			}
			break;
		case SPItemIdType.MasterSeriesId:
			if (flag)
			{
				return rawID.Substring(0, rawID.IndexOf('.'));
			}
			if (flag2)
			{
				return rawID.Substring(rawID.LastIndexOf('.') + 1);
			}
			break;
		}
		throw new ArgumentException();
	}

	internal static byte[] ByteArrayFromString(string str)
	{
		UTF8Encoding uTF8Encoding = new UTF8Encoding();
		return uTF8Encoding.GetBytes(str);
	}

	internal static string StringFromByteArray(byte[] rgb)
	{
		UTF8Encoding uTF8Encoding = new UTF8Encoding();
		return uTF8Encoding.GetString(rgb);
	}

	/// <param name="prefixedUrl"></param>
	public static string GetServerRelativeUrlFromPrefixedUrl(string prefixedUrl)
	{
		if (string.IsNullOrEmpty(prefixedUrl) || SPContext.Current == null)
		{
			return prefixedUrl;
		}
		return UrlFromPrefixedUrlCore(prefixedUrl, null, null);
	}

	public static string ReplaceEmbeddedPrefixedUrlsWithServerRelativeUrls(string value)
	{
		return ReplaceEmbeddedPrefixedUrlsWithServerRelativeUrls(value, ecmaScriptStringLiteralEncode: false);
	}

	public static string ReplaceEmbeddedPrefixedUrlsWithServerRelativeUrls(string value, bool ecmaScriptStringLiteralEncode)
	{
		if (value == null)
		{
			return null;
		}
		if (value.Length <= 0)
		{
			return string.Empty;
		}
		string text = GetServerRelativeUrlFromPrefixedUrl(WebRelativeUrlPrefix);
		string text2 = GetServerRelativeUrlFromPrefixedUrl(SiteRelativeUrlPrefix);
		string text3 = GetServerRelativeUrlFromPrefixedUrl("~layouts/");
		string text4 = SPUrlUtility.CombineUrl(text, text3);
		string text5 = SPUrlUtility.CombineUrl(text2, text3);
		if (ecmaScriptStringLiteralEncode)
		{
			text = SPHttpUtility.EcmaScriptStringLiteralEncode(text);
			text2 = SPHttpUtility.EcmaScriptStringLiteralEncode(text2);
			text3 = SPHttpUtility.EcmaScriptStringLiteralEncode(text3);
			text4 = SPHttpUtility.EcmaScriptStringLiteralEncode(text4);
			text5 = SPHttpUtility.EcmaScriptStringLiteralEncode(text5);
		}
		if (!string.IsNullOrEmpty(text))
		{
			value = value.Replace(WebRelativeUrlPrefix, text);
		}
		if (!string.IsNullOrEmpty(text2))
		{
			value = value.Replace(SiteRelativeUrlPrefix, text2);
		}
		if (!string.IsNullOrEmpty(text3))
		{
			value = value.Replace("~layouts/", text3);
		}
		if (!string.IsNullOrEmpty(text4))
		{
			value = value.Replace("~siteLayouts/", text4);
		}
		if (!string.IsNullOrEmpty(text5))
		{
			value = value.Replace("~siteCollectionLayouts/", text5);
		}
		return value;
	}

	internal static string UrlFromPrefixedUrlCore(string prefixedUrl, string webUrl, string siteUrl)
	{
		if (prefixedUrl == null || prefixedUrl.Length <= 1 || prefixedUrl[0] != '~')
		{
			return prefixedUrl;
		}
		StringBuilder stringBuilder = new StringBuilder(prefixedUrl.Length);
		int num = -1;
		if (prefixedUrl.StartsWith(WebRelativeUrlPrefix, StringComparison.OrdinalIgnoreCase))
		{
			if (webUrl == null)
			{
				stringBuilder.Append(SPContext.Current.Web.ServerRelativeUrl);
			}
			else
			{
				stringBuilder.Append(webUrl);
			}
			num = WebRelativeUrlPrefix.Length;
		}
		else if (prefixedUrl.StartsWith(SiteRelativeUrlPrefix, StringComparison.OrdinalIgnoreCase))
		{
			if (siteUrl == null)
			{
				stringBuilder.Append(SPContext.Current.Site.ServerRelativeUrl);
			}
			else
			{
				stringBuilder.Append(siteUrl);
			}
			num = SiteRelativeUrlPrefix.Length;
		}
		else if (prefixedUrl.StartsWith("~layouts/", StringComparison.OrdinalIgnoreCase))
		{
			stringBuilder.Append(ContextLayoutsFolder);
			num = "~layouts/".Length;
		}
		else if (prefixedUrl.StartsWith("~siteLayouts/", StringComparison.OrdinalIgnoreCase))
		{
			if (webUrl == null)
			{
				stringBuilder.Append(SPContext.Current.Web.ServerRelativeUrl);
			}
			else
			{
				stringBuilder.Append(webUrl);
			}
			if (stringBuilder.Length <= 0 || stringBuilder[stringBuilder.Length - 1] != '/')
			{
				stringBuilder.Append('/');
			}
			stringBuilder.Append(ContextLayoutsFolder);
			num = "~siteLayouts/".Length;
		}
		else
		{
			if (!prefixedUrl.StartsWith("~siteCollectionLayouts/", StringComparison.OrdinalIgnoreCase))
			{
				return prefixedUrl;
			}
			if (siteUrl == null)
			{
				stringBuilder.Append(SPContext.Current.Site.ServerRelativeUrl);
			}
			else
			{
				stringBuilder.Append(siteUrl);
			}
			if (stringBuilder.Length <= 0 || stringBuilder[stringBuilder.Length - 1] != '/')
			{
				stringBuilder.Append('/');
			}
			stringBuilder.Append(ContextLayoutsFolder);
			num = "~siteCollectionLayouts/".Length;
		}
		if (stringBuilder.Length <= 0 || stringBuilder[stringBuilder.Length - 1] != '/')
		{
			stringBuilder.Append('/');
		}
		stringBuilder.Append(prefixedUrl.Substring(num));
		return stringBuilder.ToString();
	}

	internal static string GetUrlFromLCIDTokenUrl(string orig)
	{
		return orig.Replace("~lcid", Thread.CurrentThread.CurrentUICulture.LCID.ToString(CultureInfo.InvariantCulture));
	}

	/// <param name="fullName"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static byte[] GetBinaryUserId(string fullName)
	{
		if (IsWindowsAuthenticationModeLoginName(fullName))
		{
			throw new ArgumentException();
		}
		return GetBinaryUserIDFromFullName(new UTF8Encoding(), fullName);
	}

	public static byte[] GetBinaryUserIdFromUserId(string userId)
	{
		if (IsWindowsAuthenticationModeLoginName(userId))
		{
			throw new ArgumentException(null, "userId");
		}
		return GetBinaryUserIDFromFullUserKey(new UTF8Encoding(), userId);
	}

	public static string TryGetStringFromBinaryUserId(byte[] binaryUserId, out Exception ex)
	{
		ex = null;
		if (binaryUserId == null)
		{
			throw new ArgumentNullException("binaryUserId");
		}
		UTF8Encoding uTF8Encoding = new UTF8Encoding();
		try
		{
			return uTF8Encoding.GetString(binaryUserId);
		}
		catch (Exception ex2)
		{
			ex = ex2;
			return null;
		}
	}

	public static string GetUserKeyFromUserName(string userName)
	{
		if (userName == null)
		{
			throw new ArgumentNullException("userName");
		}
		if (string.IsNullOrEmpty(userName))
		{
			throw new ArgumentException(SPResource.GetString("ArgumentIsEmptyString"), "userName");
		}
		if (userName.Length > 249 || IsWindowsAuthenticationModeLoginName(userName))
		{
			throw new SPException(SPResource.GetString("InvalidLoginAccount", userName));
		}
		string providerName = GetProviderName(userName);
		if (!string.Equals(providerName, "i", StringComparison.OrdinalIgnoreCase))
		{
			throw new SPException(SPResource.GetString("InvalidLoginAccount", userName));
		}
		return GetFullUserKeyFromFullName(userName);
	}

	internal static string GetFullUserKeyFromFullName(string fullName)
	{
		string text = null;
		string text2 = null;
		bool flag = false;
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedUserKeyPipeline))
		{
			if (SPSecurity.UseMembershipUserKey)
			{
				string providerName = GetProviderName(fullName);
				string accountName = GetAccountName(fullName);
				if (string.Equals(providerName, "i", StringComparison.OrdinalIgnoreCase))
				{
					string providerUserKey = SPClaimProviderManager.GetProviderUserKey(accountName);
					return FormatAccountName(providerName, providerUserKey);
				}
			}
			return fullName;
		}
		if (string.IsNullOrEmpty(fullName))
		{
			ULS.SendTraceTag(6169370u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Medium, "The fullName was null or empty.");
			throw new ArgumentNullException("fullName");
		}
		if ((text2 = GetProviderName(fullName)) == null || string.IsNullOrEmpty(text2))
		{
			ULS.SendTraceTag(6169371u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "The fullName was not a claims user name as it didn't have a provider. FullName: '{0}'", fullName);
			throw new ArgumentException("fullName");
		}
		if (!string.Equals(text2, "i", StringComparison.OrdinalIgnoreCase) && !(flag = string.Equals(text2, "c", StringComparison.OrdinalIgnoreCase)))
		{
			ULS.SendTraceTag(6169372u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "The fullName was not a claims user name as the provider was unknown. FullName: '{0}'", fullName);
			throw new ArgumentException("fullName");
		}
		if (!SPSecurity.UseMembershipUserKey)
		{
			ULS.SendTraceTag(6169373u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Medium, "SPSecurity.UseMembershipUserKey is returning false so using input fullname as user key. FullName: '{0}'", fullName);
			text = fullName;
		}
		else if (flag)
		{
			text = fullName;
			ULS.SendTraceTag(6169374u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Verbose, "Getting user key for non-user so using input fullname as user key. FullName: '{0}'.", fullName);
		}
		else
		{
			ULS.SendTraceTag(6169375u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Verbose, "Getting user key for user. FullName: '{0}'.", fullName);
			bool flag2 = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.ThrowOnUserKeyFailure);
			string accountName2 = GetAccountName(fullName);
			string providerUserKey2 = SPClaimProviderManager.GetProviderUserKey(accountName2);
			text = FormatAccountName(text2, providerUserKey2);
			if (string.IsNullOrEmpty(providerUserKey2) && flag2)
			{
				ULS.SendTraceTag(6169376u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "Failed to get user key value. Value was null or empty. Throwing exception. FullName: '{0}'", fullName);
				throw new InvalidOperationException();
			}
			if (string.IsNullOrEmpty(providerUserKey2) && !flag2)
			{
				ULS.SendTraceTag(6169377u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "Failed to get user key value. Value was null or empty. Using input fullname as user key. FullName: '{0}'", fullName);
				text = fullName;
			}
			else if (string.Equals(text, fullName, StringComparison.OrdinalIgnoreCase) && flag2)
			{
				ULS.SendTraceTag(6169378u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.High, "User key and fullName are identical. FullName: '{0}'.", fullName);
			}
			else
			{
				ULS.SendTraceTag(6169379u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Verbose, "Successfully got user key for user. FullName: '{0}'.", fullName);
			}
		}
		return text;
	}

	internal static string GetFullUserKeyFromIdentityNoThrow(IClaimsIdentity claimsIdentity)
	{
		string text = null;
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedUserKeyPipelineForUserEngagement))
		{
			try
			{
				if (claimsIdentity == null)
				{
					throw new ArgumentNullException("claimsIdentity");
				}
				if (!SPSecurity.UseMembershipUserKey)
				{
					throw new InvalidOperationException();
				}
				text = null;
				if (claimsIdentity.IsAuthenticated && !string.IsNullOrEmpty(claimsIdentity.Name))
				{
					string providerUserKey = SPClaimProviderManager.GetProviderUserKey(claimsIdentity, claimsIdentity.Name);
					text = FormatAccountName("i", providerUserKey);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6366594u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Exception getting user key form claim identity. ClaimIdentity Name: '{0}', Exception: '{1}'.", (claimsIdentity == null) ? "null" : claimsIdentity.Name, ex);
				text = null;
			}
		}
		else
		{
			try
			{
				if (claimsIdentity == null)
				{
					ULS.SendTraceTag(6366552u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "The claimsIdentity is null.");
					text = null;
				}
				else if (!claimsIdentity.IsAuthenticated)
				{
					ULS.SendTraceTag(6366553u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Verbose, "The claimsIdentity's is not authenticated.");
					text = null;
				}
				else if (string.IsNullOrEmpty(claimsIdentity.Name))
				{
					ULS.SendTraceTag(6366554u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "The claimsIdentity's Name property is null or empty.");
					text = null;
				}
				else if (!SPSecurity.UseMembershipUserKey)
				{
					ULS.SendTraceTag(6366555u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "SPSecurity.UseMembershipUserKey is returning false. CaimIdentity Name: '{0}'.", claimsIdentity.Name);
					text = null;
				}
				else if (claimsIdentity is WindowsClaimsIdentity)
				{
					if (!SPSecurity.RunningInSecurityTokenServiceContext)
					{
						ULS.SendTraceTag(6366556u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "Current thread identity is windows claim identity but not on a call to the security token service.");
						text = null;
					}
					else if (!IsWindowsNT4StyleAccountName(claimsIdentity.Name))
					{
						ULS.SendTraceTag(6366557u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "Current thread identity is windows claim identity but not a domain\\username. ClaimIdentity Name: '{0}'.", claimsIdentity.Name);
						text = null;
					}
					else
					{
						try
						{
							SPClaim userIdentityClaim = SPActiveDirectoryClaimProvider.CreateUserClaim(claimsIdentity.Name);
							SPClaim userKeyClaim = SPClaimUserKeyUtility.GetUserKeyClaim(claimsIdentity, userIdentityClaim);
							text = SPClaimUserKeyUtility.GetUserKeyStringFromUserKeyClaim(userKeyClaim);
							ULS.SendTraceTag(6366558u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Medium, "Current thread identity is claim auth. Result: '{0}'.", text);
						}
						catch (Exception ex2)
						{
							ULS.SendTraceTag(6366559u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "Exception getting user key claim for windows user. ClaimIdentity Name: '{0}', Exception: '{1}'.", claimsIdentity.Name, ex2);
							text = null;
						}
						if (string.IsNullOrEmpty(text))
						{
							ULS.SendTraceTag(6366560u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "Failed to get user key value. Value is null or empty. ClaimIdentity Name: '{0}'.", claimsIdentity.Name);
						}
						else
						{
							ULS.SendTraceTag(6366561u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Verbose, "Got user key from claims identity. ClaimIdentity Name: '{0}'.", claimsIdentity.Name);
						}
					}
				}
				else
				{
					ULS.SendTraceTag(6366562u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Verbose, "Getting user key for identity. ClaimIdentity Name: '{0}'.", claimsIdentity.Name);
					try
					{
						text = SPClaimUserKeyUtility.GetUserKeyString(claimsIdentity);
					}
					catch (Exception ex3)
					{
						ULS.SendTraceTag(6366563u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "Exception getting user key value for claims identity. ClaimIdentity Name: '{0}', Exception: '{1}'.", claimsIdentity.Name, ex3);
						text = null;
					}
					if (string.IsNullOrEmpty(text))
					{
						ULS.SendTraceTag(6366592u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "Failed to get user key value. Value is null or empty. ClaimIdentity Name: '{0}'", claimsIdentity.Name);
					}
					else
					{
						ULS.SendTraceTag(6366593u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Verbose, "Got user key from claims identity. ClaimIdentity Name: '{0}'.", claimsIdentity.Name);
					}
				}
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(7090318u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "Exception getting user key form claim identity. ClaimIdentity Name: '{0}', Exception: '{1}'.", (claimsIdentity == null) ? "null" : claimsIdentity.Name, ex4);
				text = null;
			}
		}
		return text;
	}

	internal static string GetFullUserKeyFromWebNoThrow(HttpContext context)
	{
		if (context == null)
		{
			ULS.SendTraceTag(6366595u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Verbose, "The context was null.");
			return null;
		}
		string text = null;
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedUserKeyPipelineForUserEngagement))
		{
			try
			{
				SPWeb sPWeb = SPControl.TryGetContextWeb(context);
				if (sPWeb != null && sPWeb.CurrentUser != null && sPWeb.CurrentUser.SystemUserKey != null)
				{
					return sPWeb.CurrentUser.SystemUserKey;
				}
				return null;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6366600u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Exception getting user key form SPWeb's current user. Exception: '{0}'.", ex);
				return null;
			}
		}
		try
		{
			SPWeb sPWeb2 = SPControl.TryGetContextWeb(context);
			if (sPWeb2 == null)
			{
				ULS.SendTraceTag(6366596u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "Could not get SPWeb so could not get user key.");
				return null;
			}
			if (sPWeb2.CurrentUser == null)
			{
				ULS.SendTraceTag(6366597u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "SPWeb does not have current user so could not get user key.");
				return null;
			}
			if (string.IsNullOrEmpty(sPWeb2.CurrentUser.SystemUserKey))
			{
				ULS.SendTraceTag(6366598u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "SPWeb's current user does not have user key.");
				return null;
			}
			ULS.SendTraceTag(6366599u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Medium, "Got user key from SPWeb's current user.");
			return sPWeb2.CurrentUser.SystemUserKey;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(7090319u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "Exception getting user key form SPWeb's current user. Exception: '{0}'.", ex2);
			return null;
		}
	}

	internal static string GetFullUserKeyFromLoginName(string userNameSuffix)
	{
		string text = null;
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedUserKeyPipelineForUserEngagement))
		{
			string providerUserKey = SPClaimProviderManager.GetProviderUserKey(userNameSuffix);
			text = FormatAccountName(providerUserKey);
		}
		else
		{
			if (userNameSuffix == null)
			{
				ULS.SendTraceTag(6366601u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "The userNameSuffix is null.");
				throw new ArgumentNullException("userNameSuffix");
			}
			if (string.IsNullOrEmpty(userNameSuffix))
			{
				ULS.SendTraceTag(6366602u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "The userNameSuffix is empty.");
				throw new ArgumentException(SPResource.GetString("ArgumentIsEmptyString"), "userNameSuffix");
			}
			if (!SPSecurity.UseMembershipUserKey)
			{
				ULS.SendTraceTag(6366603u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "SPSecurity.UseMembershipUserKey is returning false. Throwing exception. UserNameSuffix: '{0}'.", userNameSuffix);
				throw new InvalidOperationException();
			}
			ULS.SendTraceTag(6366604u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Verbose, "Getting user key for user name suffix. UserNameSuffix: '{0}'.", userNameSuffix);
			bool flag = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.ThrowOnUserKeyFailure);
			text = SPClaimUserKeyUtility.GetUserKeyString(userNameSuffix);
			if (string.IsNullOrEmpty(text) && flag)
			{
				ULS.SendTraceTag(6366605u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "Failed to get user key value. Value is null or empty. Throwing exception. UserNameSuffix: '{0}'.", userNameSuffix);
				throw new InvalidOperationException();
			}
			if (string.IsNullOrEmpty(text) && !flag)
			{
				ULS.SendTraceTag(6366606u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Unexpected, "Failed to get user key value. Value is null or empty. Using input userNameSuffix as user key. UserNameSuffix: '{0}'.", userNameSuffix);
				text = FormatAccountName(userNameSuffix);
			}
			else if (text.EndsWith(userNameSuffix, StringComparison.OrdinalIgnoreCase))
			{
				ULS.SendTraceTag(6366607u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.High, "Successfully got user key for user. User key and userNameSuffix are identical. UserNameSuffix: '{0}'.", userNameSuffix);
			}
			else
			{
				ULS.SendTraceTag(6366608u, ULSCat.msoulscat_WSS_UserKey, ULSTraceLevel.Medium, "Successfully got user key for user. UserNameSuffix: '{0}'.", userNameSuffix);
			}
		}
		return text;
	}

	internal static byte[] GetBinaryUserIDFromFullUserKey(UTF8Encoding encoding, string userKey)
	{
		return encoding.GetBytes(userKey.ToLowerInvariant());
	}

	internal static byte[] GetBinaryUserIDFromFullName(UTF8Encoding encoding, string fullName)
	{
		return encoding.GetBytes(GetFullUserKeyFromFullName(fullName).ToLowerInvariant());
	}

	/// <param name="provider"></param>
	/// <param name="user"></param>
	public static string FormatAccountName(string provider, string user)
	{
		if (string.IsNullOrEmpty(provider) || string.IsNullOrEmpty(user))
		{
			throw new ArgumentNullException();
		}
		if (provider.Contains(":"))
		{
			throw new ArgumentException();
		}
		return provider + ":" + user;
	}

	/// <param name="user"></param>
	public static string FormatAccountName(string user)
	{
		return FormatAccountName(Membership.Provider.Name, user);
	}

	/// <param name="fullName"></param>
	public static string GetProviderName(string fullName)
	{
		if (string.IsNullOrEmpty(fullName))
		{
			throw new ArgumentNullException();
		}
		int num = fullName.IndexOf(':');
		if (num != -1)
		{
			return fullName.Substring(0, num);
		}
		return string.Empty;
	}

	/// <param name="fullName"></param>
	public static string GetAccountName(string fullName)
	{
		if (string.IsNullOrEmpty(fullName))
		{
			throw new ArgumentNullException();
		}
		return fullName.Substring(fullName.IndexOf(':') + 1);
	}

	internal static bool IsWindowsAuthenticationModeLoginName(string loginName)
	{
		if (loginName.IndexOf(':') > 0)
		{
			return false;
		}
		return true;
	}

	internal static bool IsWindowsNT4StyleAccountName(string userName)
	{
		bool result = false;
		if (string.IsNullOrEmpty(userName))
		{
			result = false;
		}
		else if (userName.IndexOf(':') > 0)
		{
			result = false;
		}
		else
		{
			bool flag = false;
			try
			{
				SPClaimEncodingManager.DecodeClaimFromFormsSuffix(userName);
				flag = true;
			}
			catch (ArgumentException)
			{
				flag = false;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(6366609u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Exception calling DecodeClaimFromFormsSuffix. UserName: '{0}', Exception: '{1}'.", userName, ex2);
				flag = false;
			}
			if (!flag)
			{
				string[] array = userName.Split('\\');
				if (2 == array.Length && !string.IsNullOrEmpty(array[0]) && !string.IsNullOrEmpty(array[1]))
				{
					result = true;
				}
			}
		}
		return result;
	}

	internal static void FilterValidLoginName(string loginName, SPSite site)
	{
		SPGlobal.FilterBlankSize(loginName, 251, "loginName");
		string providerName = GetProviderName(loginName);
		string accountName = GetAccountName(loginName);
		if (string.IsNullOrEmpty(accountName) || accountName.Length > 249)
		{
			throw new SPException(SPResource.GetString("InvalidLoginAccount", loginName));
		}
		bool flag = IsWindowsAuthenticationModeLoginName(loginName);
		if (!flag && SPClaimEncodingManager.IsEncodedClaim(loginName))
		{
			if (!site.WebApplication.IsAdministrationWebApplication && !site.WebApplication.UseClaimsAuthentication)
			{
				throw new SPException(SPResource.GetString("InvalidLoginAccount", loginName));
			}
		}
		else
		{
			if (flag)
			{
				return;
			}
			bool flag2 = false;
			foreach (SPUrlZone key in site.WebApplication.IisSettings.Keys)
			{
				SPIisSettings sPIisSettings = site.WebApplication.IisSettings[key];
				if (sPIisSettings.AuthenticationMode != AuthenticationMode.Windows && (StsCompareStrings(providerName, sPIisSettings.MembershipProviderName) || StsCompareStrings(providerName, sPIisSettings.RoleManagerName)))
				{
					flag2 = true;
					break;
				}
			}
			if (!flag2)
			{
				throw new SPException(SPResource.GetString("InvalidLoginAccount", loginName));
			}
		}
	}

	internal static string GetLoginNameFromCurrentUserIdentity(SPContext context)
	{
		if (context == null || !SPUtilityInternal.IsUserAuthenticated)
		{
			return null;
		}
		SPWebApplication sPWebApplication = SPWebApplication.Lookup(new Uri(context.Site.Url));
		if (!(sPWebApplication != null) || !sPWebApplication.UseClaimsAuthentication || !(SPUtilityInternal.CurrentUserIdentity is IClaimsIdentity))
		{
			return SPUtilityInternal.CurrentUserIdentity.Name;
		}
		return FormatAccountName(SPUtilityInternal.CurrentUserIdentity.Name);
	}

	internal static void FixXmlForDependentLookup(XmlDocument xd, XmlElement xe)
	{
		if (xd == null)
		{
			throw new ArgumentNullException("xd");
		}
		if (xe == null)
		{
			throw new ArgumentNullException("xe");
		}
		string namedStringItem = SPGlobal.GetNamedStringItem(xe, "Type");
		if (SPField.GetFieldType(namedStringItem) == SPFieldType.Lookup && SPGlobal.GetNamedStringItem(xe, "FieldRef") != null)
		{
			SPGlobal.SetNamedBoolItem(xd, xe, "ReadOnly", bValue: true);
		}
	}

	internal static void ValidateXmlForDepLookup(XmlElement xeOld, XmlElement xeNew)
	{
		if (xeOld == null)
		{
			throw new ArgumentNullException("xeOld");
		}
		if (xeNew == null)
		{
			throw new ArgumentNullException("xeNew");
		}
		string namedStringItem = SPGlobal.GetNamedStringItem(xeOld, "Type");
		string namedStringItem2 = SPGlobal.GetNamedStringItem(xeOld, "FieldRef");
		if (SPField.GetFieldType(namedStringItem) != SPFieldType.Lookup)
		{
			return;
		}
		if (!string.IsNullOrEmpty(namedStringItem2))
		{
			if (IsGuid(namedStringItem2))
			{
				string namedStringItem3 = SPGlobal.GetNamedStringItem(xeNew, "FieldRef");
				if (string.IsNullOrEmpty(namedStringItem3))
				{
					xeNew.SetAttribute("FieldRef", namedStringItem2);
				}
				string namedStringItem4 = SPGlobal.GetNamedStringItem(xeNew, "List");
				if (string.IsNullOrEmpty(namedStringItem4))
				{
					namedStringItem4 = SPGlobal.GetNamedStringItem(xeOld, "List");
					xeNew.SetAttribute("List", namedStringItem4);
				}
				namedStringItem4 = SPGlobal.GetNamedStringItem(xeNew, "ShowField");
				if (string.IsNullOrEmpty(namedStringItem4))
				{
					namedStringItem4 = SPGlobal.GetNamedStringItem(xeOld, "ShowField");
					xeNew.SetAttribute("ShowField", namedStringItem4);
				}
			}
		}
		else
		{
			xeNew.RemoveAttribute("FieldRef");
		}
	}

	internal static bool IsAccountARole(string fullName, SPSite site)
	{
		if (IsWindowsAuthenticationModeLoginName(fullName))
		{
			return false;
		}
		string providerName = GetProviderName(fullName);
		if (string.IsNullOrEmpty(providerName))
		{
			return false;
		}
		bool result = false;
		foreach (SPUrlZone key in site.WebApplication.IisSettings.Keys)
		{
			SPIisSettings sPIisSettings = site.WebApplication.IisSettings[key];
			if (sPIisSettings.AuthenticationMode != AuthenticationMode.Windows && StsCompareStrings(providerName, sPIisSettings.RoleManagerName))
			{
				result = true;
				break;
			}
		}
		return result;
	}

	[SubsetCallableIncludeInternalMember]
	internal static List<string> ParseMultiColumnValue(string value)
	{
		return SPFieldMultiColumnValue.ParseMultiColumnValue(value);
	}

	internal static List<string> ParseMultiColumnValue(string value, SPGlobal.DelimiterType delimiterType)
	{
		return SPFieldMultiColumnValue.ParseMultiColumnValue(value, delimiterType);
	}

	[SubsetCallableIncludeInternalMember]
	internal static string ConvertMultiColumnValueToString(List<string> columns, bool bAddLeadingTailingDelimiter)
	{
		return SPFieldMultiColumnValue.ConvertMultiColumnValueToString(columns, bAddLeadingTailingDelimiter, bPreserveEmpty: false);
	}

	internal static string ConvertMultiColumnValueToString(List<string> columns, bool bAddLeadingTailingDelimiter, bool bPreserveEmpty)
	{
		return SPFieldMultiColumnValue.ConvertMultiColumnValueToString(columns, bAddLeadingTailingDelimiter, bPreserveEmpty);
	}

	/// <param name="context"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static string GetPageUrlPath(HttpContext context)
	{
		if (context == null || context.Items == null)
		{
			throw new ArgumentNullException("context");
		}
		string text = context.Items["WSS_PageUrlPath"] as string;
		if (text == null || text.Length == 0)
		{
			text = SPGlobal.GetVTIRequestUrl(context.Request, null).ToString();
			int num = text.IndexOf("?");
			if (num > 0)
			{
				text = text.Substring(0, num);
			}
			context.Items["WSS_PageUrlPath"] = text;
		}
		return text;
	}

	/// <param name="url"></param>
	public static string GetUrlFileName(string url)
	{
		if (url == null)
		{
			throw new ArgumentNullException("url");
		}
		int num = url.IndexOf('?');
		if (num >= 0)
		{
			url = url.Substring(0, num);
		}
		Microsoft.SharePoint.WebPartPages.Utility.SplitUrl(url, out var _, out var leafName);
		return leafName;
	}

	internal static string GetUrlLeafExtension(string url)
	{
		string urlFileName = GetUrlFileName(url);
		int num = urlFileName.LastIndexOf('.');
		return urlFileName.Substring(num + 1);
	}

	/// <param name="url"></param>
	public static string GetUrlDirectory(string url)
	{
		if (url == null)
		{
			throw new ArgumentNullException("url");
		}
		int num = url.IndexOf('?');
		if (num >= 0)
		{
			url = url.Substring(0, num);
		}
		Microsoft.SharePoint.WebPartPages.Utility.SplitUrl(url, out var dirName, out var _);
		return dirName;
	}

	internal static string GetServerRelativePageUrlPath(HttpContext context)
	{
		Uri uri = new Uri(GetPageUrlPath(context));
		return uri.AbsolutePath;
	}

	internal static bool GetServerRelativeUrlFromUrlNoQueryDecode(SPWeb web, ref string storeUrl)
	{
		if (web == null)
		{
			return false;
		}
		string text = storeUrl;
		try
		{
			string text2 = null;
			int num = text.IndexOf("?", StringComparison.OrdinalIgnoreCase);
			if (num != -1)
			{
				text2 = text.Substring(num);
			}
			storeUrl = web.GetServerRelativeUrlFromUrl(text, includeQueryString: false, canonicalizeUrl: true);
			if (!string.IsNullOrEmpty(text2))
			{
				storeUrl += text2;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4585154u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Failed to get a server-relative URL from input: \"{0}\", {1}", text, ex.Message);
			storeUrl = text;
			return false;
		}
		return true;
	}

	internal static string StoreUrlComponentsToServerUrl(string dirName, string leafName)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (!string.IsNullOrEmpty(dirName))
		{
			stringBuilder.Append('/');
			stringBuilder.Append(dirName);
		}
		if (!string.IsNullOrEmpty(leafName))
		{
			stringBuilder.Append('/');
			stringBuilder.Append(leafName);
		}
		if (stringBuilder.Length == 0)
		{
			stringBuilder.Append('/');
		}
		return stringBuilder.ToString();
	}

	internal static void ServerUrlToStoreUrlComponents(string strSvrUrl, out string strDirName, out string strLeafName)
	{
		strDirName = string.Empty;
		strLeafName = string.Empty;
		if (!(strSvrUrl != "/"))
		{
			return;
		}
		int num = strSvrUrl.LastIndexOf('/');
		if (num <= -1)
		{
			return;
		}
		if (num > 0)
		{
			if (strSvrUrl.Substring(0, 1) == "/")
			{
				strDirName = strSvrUrl.Substring(1, num - 1);
			}
			else
			{
				strDirName = strSvrUrl.Substring(0, num);
			}
		}
		if (strSvrUrl.Length > num + 1)
		{
			strLeafName = strSvrUrl.Substring(num + 1, strSvrUrl.Length - num - 1);
		}
	}

	internal static string ServerUrlToStoreUrl(string storeUrl)
	{
		return storeUrl.Substring(1);
	}

	internal static string ServerUrlToStoreUrl(string serverUrl, bool withFolderUrlSupport)
	{
		string text = ServerUrlToStoreUrl(serverUrl);
		if (withFolderUrlSupport && !string.IsNullOrEmpty(text))
		{
			int num = text.Length - 1;
			if (text[num] == '/')
			{
				text = text.Substring(0, num);
			}
		}
		return text;
	}

	internal static string GetStringNullOrEmptyMessage(string paramName)
	{
		return SPResource.GetString("StringNullOrEmptyMessage", paramName);
	}

	internal static bool IsCheckedOut(SPItem item)
	{
		return !string.IsNullOrEmpty(GetCheckedOutUserId(item));
	}

	internal static string GetCheckedOutUserId(SPItem item)
	{
		if (item is SPListItem)
		{
			SPListItem sPListItem = (SPListItem)item;
			if (sPListItem.ParentList.BaseType == SPBaseType.DocumentLibrary)
			{
				return (string)item["CheckoutUser"];
			}
		}
		return null;
	}

	public static bool CryptSafeEquals(string str1, string str2)
	{
		if (str1 == null || str2 == null || str1.Length != str2.Length)
		{
			return false;
		}
		int num = 0;
		for (int i = 0; i < str1.Length; i++)
		{
			num |= str1[i] ^ str2[i];
		}
		return num == 0;
	}

	internal static bool IsCheckedOutToSystem(SPItem item)
	{
		bool result = false;
		using (new SPMonitoredScope("IsCheckedOutToSystem", 250u, new SPSqlQueryCounter(0)))
		{
			string checkedOutUserId = GetCheckedOutUserId(item);
			if (!string.IsNullOrEmpty(checkedOutUserId))
			{
				SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(checkedOutUserId);
				if (sPFieldLookupValue != null && sPFieldLookupValue.LookupId == 1073741823)
				{
					result = true;
				}
			}
		}
		return result;
	}

	private static bool IsRunningAsSystem(SPUser user)
	{
		if (user != null)
		{
			return user.ID == 1073741823;
		}
		return false;
	}

	internal static bool IsLockedAsReadOnly(SPItem item, SPWeb web)
	{
		if (IsCheckedOutToSystem(item))
		{
			return !IsRunningAsSystem(web.CurrentUser);
		}
		return false;
	}

	internal static ulong ConvertInt32PairToULong(int iHigh, int iLow)
	{
		return ((ulong)(uint)iHigh << 32) | (uint)iLow;
	}

	internal static ulong ConvertInt32PairToULong(string high, string low)
	{
		int iHigh = Convert.ToInt32(high, CultureInfo.InvariantCulture);
		int iLow = Convert.ToInt32(low, CultureInfo.InvariantCulture);
		return ConvertInt32PairToULong(iHigh, iLow);
	}

	internal static void ConvertULongToInt32HexPair(ulong value, out string high, out string low)
	{
		high = "0x" + (value >> 32).ToString("X", CultureInfo.InvariantCulture);
		low = "0x" + (value & 0xFFFFFFFFu).ToString("X", CultureInfo.InvariantCulture);
	}

	internal static string RemoveLineBreaks(string str)
	{
		StringBuilder stringBuilder = new StringBuilder(str.Length);
		for (int i = 0; i < str.Length; i++)
		{
			char c = str[i];
			if (c != '\n')
			{
				if (string.CompareOrdinal(str, i, Environment.NewLine, 0, Environment.NewLine.Length) == 0)
				{
					i += Environment.NewLine.Length - 1;
				}
				else if (c != '\r')
				{
					stringBuilder.Append(c);
				}
			}
		}
		return stringBuilder.ToString();
	}

	internal static string MakeAlphaDigit(string str, int maxLength)
	{
		int num = 0;
		StringBuilder stringBuilder = new StringBuilder(str.Length);
		for (int i = 0; i < str.Length; i++)
		{
			if (maxLength != -1 && num >= maxLength)
			{
				break;
			}
			char c = str[i];
			if (char.IsLetterOrDigit(c))
			{
				num++;
				stringBuilder.Append(c);
			}
		}
		return stringBuilder.ToString();
	}

	/// <param name="roles"></param>
	/// <param name="webGroupId"></param>
	public static SPRoleDefinition GetRoleDefinitionFromLegacyWebGroupId(SPRoleDefinitionCollection roles, int webGroupId)
	{
		if (roles == null)
		{
			throw new ArgumentNullException("roles");
		}
		for (int i = 0; i < roles.Count; i++)
		{
			if (roles[i] != null && webGroupId == roles[i].LegacyWebGroupId)
			{
				return roles[i];
			}
		}
		throw new ArgumentException();
	}

	internal static SPSecurableObject GetSecurableObjectFromUrl(SPWeb web, string objectUrl)
	{
		Guid listId;
		object objectForUrl = web.GetObjectForUrl(objectUrl, out listId);
		if (objectForUrl is SPList || objectForUrl is SPListItem)
		{
			return (SPSecurableObject)objectForUrl;
		}
		if (listId != Guid.Empty)
		{
			return web.Lists[listId];
		}
		return web;
	}

	internal static string GetListFormType(PAGETYPE pageType)
	{
		return pageType switch
		{
			PAGETYPE.PAGE_DISPLAYFORM => "DisplayForm", 
			PAGETYPE.PAGE_EDITFORM => "EditForm", 
			PAGETYPE.PAGE_NEWFORM => "NewForm", 
			PAGETYPE.PAGE_DEFAULTVIEW => "DefaultView", 
			PAGETYPE.PAGE_DIALOGVIEW => "DialogView", 
			PAGETYPE.PAGE_DISPLAYFORMDIALOG => "DisplayFormDialog", 
			PAGETYPE.PAGE_EDITFORMDIALOG => "EditFormDialog", 
			PAGETYPE.PAGE_NEWFORMDIALOG => "NewFormDialog", 
			PAGETYPE.PAGE_INVALID => "Invalid", 
			PAGETYPE.PAGE_NORMALVIEW => "NormalView", 
			PAGETYPE.PAGE_SOLUTIONFORM => "SolutionForm", 
			PAGETYPE.PAGE_VIEW => "View", 
			_ => null, 
		};
	}

	internal static byte[] GetTokenFromLogin(string siteUrl, string login)
	{
		if (string.IsNullOrEmpty(login))
		{
			throw new ArgumentNullException();
		}
		SPSite sPSite = null;
		byte[] array = null;
		try
		{
			sPSite = new SPSite(siteUrl);
			return sPSite.Request.GetUserToken(siteUrl, login);
		}
		finally
		{
			sPSite?.Dispose();
		}
	}

	public static bool DoesFieldSupportIsRelationship(SPFieldLookup fldLookup)
	{
		if (fldLookup == null)
		{
			return false;
		}
		using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
		{
			try
			{
				if (fldLookup is SPFieldUser || fldLookup.IsDependentLookup || fldLookup.CountRelated || fldLookup.ParentList == null || string.IsNullOrEmpty(fldLookup.LookupList) || fldLookup.LookupList == "UserInfo" || fldLookup.LookupList == "Lists" || fldLookup.LookupList == "Docs" || fldLookup.LookupList == "WebParts" || fldLookup.LookupList == "ComMd" || fldLookup.LookupList == "Webs" || fldLookup.LookupList == "Workflow" || fldLookup.LookupList == "WFTemp" || fldLookup.LookupList == "Solutions")
				{
					return false;
				}
				Guid guid = Guid.Empty;
				if (fldLookup.LookupList == "Self")
				{
					guid = fldLookup.ParentList.ID;
				}
				else
				{
					TryParseGuid(fldLookup.LookupList, out guid);
				}
				if (guid == Guid.Empty || (fldLookup.ParentList.ParentWeb != null && fldLookup.ParentList.ParentWeb.SiteUserInfoList != null && guid == fldLookup.ParentList.ParentWeb.SiteUserInfoList.ID))
				{
					return false;
				}
			}
			catch (UnauthorizedAccessException)
			{
				return false;
			}
		}
		return true;
	}

	internal static SPListItemCollection GetLookupListItems(SPList lookupList, string strLookupField)
	{
		if (lookupList == null)
		{
			return null;
		}
		if (string.IsNullOrEmpty(strLookupField))
		{
			strLookupField = "Title";
		}
		SPQuery sPQuery = new SPQuery();
		sPQuery.DatesInUtc = true;
		StringBuilder stringBuilder = new StringBuilder("<View Scope=\"RecursiveAll\"><Query>");
		stringBuilder.Append("<OrderBy><FieldRef Name=\"");
		stringBuilder.Append(strLookupField);
		stringBuilder.Append("\"/></OrderBy></Query><ViewFields><FieldRef Name=\"");
		stringBuilder.Append(strLookupField);
		stringBuilder.Append("\"/></ViewFields>");
		stringBuilder.Append("</View>");
		sPQuery.ViewXml = stringBuilder.ToString();
		return lookupList.GetItems(sPQuery);
	}

	internal static bool CurrentListThrottled(SPWeb parentWeb, SPList lookupList)
	{
		if (lookupList != null && parentWeb != null && parentWeb.Site != null && parentWeb.Site.WebApplication != null && lookupList.IsThrottled)
		{
			return !parentWeb.Site.WebApplication.CurrentUserIgnoreThrottle();
		}
		return false;
	}

	internal static SPList GetLookupList(SPWeb currentWeb, SPFieldLookup lookupField, ref SPWeb externalWeb)
	{
		if (currentWeb == null || lookupField == null)
		{
			return null;
		}
		if (lookupField.LookupList == "UserInfo")
		{
			return currentWeb.SiteUserInfoList;
		}
		if (lookupField.LookupList == "Docs")
		{
			return null;
		}
		if (lookupField.LookupList == "Self")
		{
			return currentWeb.Lists[lookupField.Fields.List.ID];
		}
		SPWeb sPWeb = currentWeb;
		using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
		{
			if (lookupField.LookupWebId != currentWeb.ID)
			{
				try
				{
					externalWeb = currentWeb.Site.OpenWeb(lookupField.LookupWebId);
					sPWeb = externalWeb;
				}
				catch (ArgumentException)
				{
					sPWeb = currentWeb;
				}
				catch (FileNotFoundException)
				{
					sPWeb = currentWeb;
				}
				catch (DirectoryNotFoundException)
				{
					sPWeb = currentWeb;
				}
				catch (UnauthorizedAccessException)
				{
					return null;
				}
			}
			try
			{
				if (lookupField.LookupList != null)
				{
					return sPWeb.Lists[new Guid(lookupField.LookupList)];
				}
			}
			catch (UnauthorizedAccessException)
			{
				return null;
			}
			catch (SPException)
			{
				return null;
			}
		}
		return null;
	}

	internal static bool DoesUserHavePermissions(SPUser user, SPBasePermissions permissionMask, SPSecurableObject securableObject)
	{
		SPBasePermissions permissions = GetPermissions(user.UserToken, securableObject);
		return (permissions & permissionMask) == permissionMask;
	}

	internal static SPBasePermissions GetPermissions(string login, SPWeb web, SPSecurableObject securableObject, bool useCache)
	{
		SPUserToken token = new SPUserToken(web.Request.GetUserToken(web.Url, login));
		SPPermissionInfo permissionsCore = GetPermissionsCore(token, securableObject, getAssignments: false, useCache);
		return permissionsCore.Permissions;
	}

	internal static SPPermissionInfo GetPermissionInfo(string userName, SPWeb web, SPSecurableObject securableObject)
	{
		SPUserToken token = new SPUserToken(web.Request.GetUserToken(web.Url, userName));
		return GetPermissionsCore(token, securableObject, getAssignments: true, useCache: false);
	}

	internal static SPBasePermissions GetPermissions(SPUserToken token, SPSecurableObject securableObject)
	{
		SPPermissionInfo permissionsCore = GetPermissionsCore(token, securableObject, getAssignments: false, useCache: false);
		return permissionsCore.Permissions;
	}

	internal static SPPermissionInfo GetPermissionsCore(SPUserToken token, SPSecurableObject securableObject, bool getAssignments, bool useCache)
	{
		SPBasePermissions permissions = SPBasePermissions.EmptyMask;
		int principalId = 0;
		int[] array = null;
		Collection<SPRoleAssignment> collection = null;
		SPWeb sPWeb = null;
		if (securableObject is SPList)
		{
			SPList sPList = (SPList)securableObject;
			sPWeb = sPList.ParentWeb;
		}
		else if (securableObject is SPListItem)
		{
			SPListItem sPListItem = (SPListItem)securableObject;
			SPList parentList = sPListItem.ParentList;
			sPWeb = parentList.ParentWeb;
		}
		else
		{
			if (!(securableObject is SPWeb))
			{
				throw new ArgumentException("securableObject");
			}
			sPWeb = (SPWeb)securableObject;
		}
		if (!sPWeb.CurrentUser.UserToken.CompareUser(token) && !securableObject.DoesUserHavePermissions(SPBasePermissions.EnumeratePermissions))
		{
			throw new UnauthorizedAccessException();
		}
		SPReusableAcl reusableAcl = securableObject.GetReusableAcl(requirePermissionCheck: false, useCache);
		string url = sPWeb.Site.Url;
		string serverRelativeUrl = sPWeb.ServerRelativeUrl;
		try
		{
			using SPSite sPSite = new SPSite(url, token);
			SPWeb sPWeb2 = sPSite.OpenWeb(serverRelativeUrl);
			permissions = sPSite.GetEffectiveRightsForAcl(reusableAcl);
			if (getAssignments)
			{
				if (sPWeb2.CurrentUser != null)
				{
					principalId = sPWeb2.CurrentUser.ID;
				}
				array = sPWeb2.GetAllGroupIdsForCurrentUser();
			}
		}
		catch (InvalidOperationException ex)
		{
			ULS.SendTraceTag(8447839u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Caught InvalidOperationException attempting to create site with user token. Exception: {0}", ex.ToString());
		}
		if (getAssignments)
		{
			collection = new Collection<SPRoleAssignment>();
			SPRoleAssignmentCollection roleAssignments = securableObject.RoleAssignments;
			SPRoleAssignment sPRoleAssignment = roleAssignments.TryGetByPrincipalId(principalId);
			if (sPRoleAssignment != null)
			{
				collection.Add(new SPRoleAssignment(null, sPRoleAssignment.Member, sPRoleAssignment.RoleDefinitionBindings));
			}
			if (array != null && array.Length > 0)
			{
				Array.Sort(array);
				int num = 0;
				int[] array2 = array;
				foreach (int num2 in array2)
				{
					if (num2 != num)
					{
						num = num2;
						sPRoleAssignment = roleAssignments.TryGetByPrincipalId(num2);
						if (sPRoleAssignment != null)
						{
							collection.Add(new SPRoleAssignment(null, sPRoleAssignment.Member, sPRoleAssignment.RoleDefinitionBindings));
						}
					}
				}
			}
		}
		return new SPPermissionInfo(permissions, collection);
	}

	internal static SPBasePermissions GetPermissionsOptimized(SPUser user, SPWeb web, SPSecurableObject securableObject)
	{
		if (user == null)
		{
			throw new ArgumentNullException("user");
		}
		if (securableObject == null)
		{
			throw new ArgumentNullException("securableObject");
		}
		if (user.ExtToken == null)
		{
			ULS.SendTraceTag(2187616u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPUtility.GetPermissions: Falling back to unoptimized code path because external token is missing");
			return GetPermissions(user.LoginName, web, securableObject, useCache: true);
		}
		if (!securableObject.DoesUserHavePermissions(SPBasePermissions.EnumeratePermissions))
		{
			throw new UnauthorizedAccessException();
		}
		SPReusableAcl reusableAcl = securableObject.GetReusableAcl(requirePermissionCheck: false, useCache: true);
		string serverRelativeUrl = web.ServerRelativeUrl;
		byte[] ppsaRawAcl = reusableAcl.Buffer;
		byte[] ppsaSTSToken = user.STSToken;
		byte[] ppsaExtToken = user.ExtToken;
		byte[] ppsaDynamicClaims = user.DynamicClaims;
		bool bAllowDynamicClaimsRefresh = false;
		return (SPBasePermissions)web.Request.GetEffectiveRightsForUser(serverRelativeUrl, ref ppsaRawAcl, reusableAcl.AnonymousMask, user.ID, user.IsSiteAdmin, user.LoginName, user.Email, user.Name, ref ppsaSTSToken, user.ExtTokenLastUpdated, ref ppsaExtToken, user.Flags, ref ppsaDynamicClaims, user.DynamicClaimsLastUpdate, user.ClaimMapVersionAtLastUpdate, bAllowDynamicClaimsRefresh);
	}

	internal static bool IsCurrentUserPolicySiteAuditor(SPSite site)
	{
		return IsCurrentUserPolicySiteAuditor(site.WebApplication, site.Zone, site.Request);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static bool IsCurrentUserSiteAuditor(SPWebApplication webApp, SPUrlZone urlZone)
	{
		using SPRequestAny sPRequestAny = SPFarm.RequestAuthAny;
		return IsCurrentUserPolicySiteAuditor(webApp, urlZone, sPRequestAny.Request);
	}

	internal static bool IsCurrentUserPolicySiteAuditor(SPWebApplication webApp, SPUrlZone urlZone)
	{
		using SPRequestAny sPRequestAny = SPFarm.RequestAuthAny;
		return IsCurrentUserPolicySiteAuditor(webApp, urlZone, sPRequestAny.Request);
	}

	private static bool IsCurrentUserPolicySiteAuditor(SPWebApplication webApp, SPUrlZone urlZone, SPRequest req)
	{
		ulong pPermGrant = 0uL;
		ulong pPermDeny = 0uL;
		SPPolicyCollection sPPolicyCollection = webApp.ZonePolicies(urlZone);
		object pvarAcl = sPPolicyCollection.PolicyCache;
		req.CalculatePermissionsForCurrentThread(ref pvarAcl, bOnlyAces: false, out pPermGrant, out pPermDeny, out var pbIsSiteAdmin, out var pbIsSiteAuditor);
		if (!pbIsSiteAdmin)
		{
			return pbIsSiteAuditor;
		}
		return true;
	}

	internal static object ObjectOrDbNull(object val)
	{
		if (val == null)
		{
			return DBNull.Value;
		}
		return val;
	}

	internal static object GuidOrDbNull(Guid guid, bool fGuidAsByteArray)
	{
		if (guid == Guid.Empty)
		{
			return DBNull.Value;
		}
		if (fGuidAsByteArray)
		{
			return guid.ToByteArray();
		}
		return guid;
	}

	internal static string TextAreaToRichTextClientScript(HtmlTextWriter output, string textAreaClientId, bool restrictedMode, bool allowAutoHyperlink, string direction, uint lcid, SPRichTextMode richTextMode, bool setFocus, string webRootUrl, bool enabled)
	{
		StringBuilder stringBuilder = new StringBuilder(256);
		string value = SPHttpUtility.EcmaScriptStringLiteralEncode(textAreaClientId);
		stringBuilder.Append("if (browseris.ie5up && (browseris.win32 || browseris.win64bit) && !IsAccessibilityFeatureEnabled()){RTE_ConvertTextAreaToRichEdit(\"");
		stringBuilder.Append(value);
		if (restrictedMode)
		{
			stringBuilder.Append("\", true");
		}
		else
		{
			stringBuilder.Append("\", false");
		}
		if (allowAutoHyperlink)
		{
			stringBuilder.Append(", true, \"");
		}
		else
		{
			stringBuilder.Append(", false, \"");
		}
		if (!string.IsNullOrEmpty(direction) && direction != "none")
		{
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(direction));
		}
		stringBuilder.Append("\", \"");
		stringBuilder.Append(SPHttpUtility.NoEncode(Convert.ToString(lcid, CultureInfo.InvariantCulture)));
		stringBuilder.Append("\", null, ");
		if (enabled)
		{
			stringBuilder.Append("true");
		}
		else
		{
			stringBuilder.Append("false");
		}
		stringBuilder.Append(", null, null, null,\"");
		if (richTextMode == SPRichTextMode.FullHtml)
		{
			stringBuilder.Append("FullHtml");
		}
		else
		{
			stringBuilder.Append("Compatible");
		}
		stringBuilder.Append("\", \"");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(webRootUrl));
		stringBuilder.Append("\"");
		stringBuilder.Append(",null,null,null,null");
		stringBuilder.Append(");}else{");
		string text = textAreaClientId + "description";
		if (IsCompatibilityLevel15Up)
		{
			stringBuilder.Append("replacePlaceholderElement");
		}
		else
		{
			stringBuilder.Append("(function (elementId, markupText)\r\n{\r\n    var el = document.getElementById(elementId);\r\n    var el2 = document.createElement('span');\r\n    var p = el.parentNode;\r\n    el2.innerHTML = markupText;\r\n    var len = el2.childNodes.length;\r\n    switch (len) {\r\n        case 0:\r\n            break;\r\n        case 1:\r\n            p.replaceChild(el2.childNodes[0], el);\r\n            break;\r\n        default:\r\n            for (var i = 0; i < len; i++) {\r\n                p.insertBefore(el2.childNodes[0], el);\r\n            }\r\n            p.removeChild(el);\r\n            break;\r\n    }\r\n})");
		}
		stringBuilder.Append("(\"" + text + "\",\"&#160;<br /><span class=\\\"ms-formdescription\\\">");
		if (richTextMode == SPRichTextMode.FullHtml)
		{
			stringBuilder.Append(SPHttpUtility.NoEncode(SPResource.GetString("FullRichTextHelpLink")));
		}
		else
		{
			stringBuilder.Append(SPHttpUtility.NoEncode(SPResource.GetString("RichTextHelpLink")));
		}
		stringBuilder.Append("</span>&#160;<br />\");};");
		output.Write("<span id=\"");
		output.Write(text);
		output.Write("\" style=\"display:none\">");
		output.Write("</span>");
		if (setFocus)
		{
			stringBuilder.Append("if (!IsAccessibilityFeatureEnabled()) { RTE_GiveEditorFirstFocus(\"");
			stringBuilder.Append(value);
			stringBuilder.Append("\"); }");
		}
		return stringBuilder.ToString();
	}

	internal static void RegisterRichTextOnSubmitClientScript(Page p, string textAreaClientId)
	{
		string text = "if (browseris.ie5up && (browseris.win32 || browseris.win64bit)) RTE_TransferIFrameContentsToTextArea('";
		text += SPHttpUtility.EcmaScriptStringLiteralEncode(textAreaClientId);
		text += "');";
		SPPageContentManager.RegisterOnSubmitStatement(p, typeof(SPUtility), "RTE_" + textAreaClientId, text);
	}

	[DirectoryServicesPermission(SecurityAction.Assert, Unrestricted = true)]
	internal static bool GetUserInfoFromAD(SPWebApplication webApplicaiton, string loginName, string userAccountDirectoryPath, out string email, out string title, out string jobTitle, out string department, out string sip, out string mobilePhone)
	{
		bool result = false;
		email = null;
		title = null;
		jobTitle = null;
		department = null;
		sip = null;
		mobilePhone = null;
		GetDomainAndPropColl(webApplicaiton, loginName, ref ResolveUserAdProperties, out var gcPath, out var propcol);
		if (gcPath == null)
		{
			result = true;
			email = string.Empty;
			title = loginName;
			jobTitle = string.Empty;
			sip = string.Empty;
			mobilePhone = string.Empty;
		}
		else if (propcol != null && SPUserUtility.DoesUserMeetDirectoryPathRestriction(propcol, userAccountDirectoryPath, includeServiceAccountDirectoryPaths: true, webApplicaiton))
		{
			result = true;
			email = SPLDAP.GetStringProp(propcol, "mail");
			title = SPLDAP.GetStringProp(propcol, "displayName");
			jobTitle = SPLDAP.GetStringProp(propcol, "title");
			department = SPLDAP.GetStringProp(propcol, "department");
			sip = SPLDAP.GetStringPropInProxyAddress(propcol, "sip:");
			mobilePhone = SPLDAP.GetStringProp(propcol, "mobile");
			if (string.IsNullOrEmpty(title))
			{
				title = loginName;
			}
		}
		return result;
	}

	[DirectoryServicesPermission(SecurityAction.Assert, Unrestricted = true)]
	internal static Dictionary<string, object> GetUserPropertiesFromAD(SPWebApplication webApplicaiton, string loginName, ref string[] origUserAdProperties)
	{
		Dictionary<string, object> dictionary = null;
		string[] resolveUserAdProperties = origUserAdProperties;
		bool flag = false;
		string[] array = origUserAdProperties;
		foreach (string text in array)
		{
			if (text == "objectSID")
			{
				flag = true;
				break;
			}
		}
		if (!flag)
		{
			resolveUserAdProperties = new string[origUserAdProperties.Length + 1];
			for (int j = 0; j < origUserAdProperties.Length; j++)
			{
				resolveUserAdProperties[j] = origUserAdProperties[j];
			}
			resolveUserAdProperties[origUserAdProperties.Length] = "objectSID";
		}
		GetDomainAndPropColl(webApplicaiton, loginName, ref resolveUserAdProperties, out var gcPath, out var propcol);
		if (gcPath != null && propcol != null)
		{
			dictionary = new Dictionary<string, object>(new SPCaseInsensitiveEqualityComparer());
			foreach (string propertyName in propcol.PropertyNames)
			{
				dictionary[propertyName] = SPLDAP.GetObjectProp(propcol, propertyName);
			}
		}
		return dictionary;
	}

	[DirectoryServicesPermission(SecurityAction.Assert, Unrestricted = true)]
	internal static object GetUserPropertyFromAD(SPWebApplication webApplicaiton, string loginName, string propertyName)
	{
		string[] origUserAdProperties = new string[1] { propertyName };
		return GetUserPropertiesFromAD(webApplicaiton, loginName, ref origUserAdProperties)?[propertyName];
	}

	private static void GetDomainAndPropColl(SPWebApplication webApplicaiton, string loginName, ref string[] resolveUserAdProperties, out SPActiveDirectoryDomain gcPath, out ResultPropertyCollection propcol)
	{
		byte[] sidFromAccountName = SPSecurity.GetSidFromAccountName(loginName);
		gcPath = null;
		propcol = null;
		int num = loginName.IndexOf('\\');
		if (num > 0)
		{
			string domainName = loginName.Substring(0, num);
			gcPath = SPUserUtility.GetDomainControllerToSearch(webApplicaiton, domainName);
		}
		if (gcPath != null)
		{
			propcol = PeopleEditor.GetUserPropCollectionBySID(gcPath, sidFromAccountName, resolveUserAdProperties, null);
		}
	}

	[DirectoryServicesPermission(SecurityAction.Assert, Unrestricted = true)]
	internal static object GetDomainPropertyFromAD(SPWebApplication webApplicaiton, string domainName, string propertyName)
	{
		try
		{
			using (SecurityContext.RevertToSelf())
			{
				SPActiveDirectoryDomain domainControllerToSearch = SPUserUtility.GetDomainControllerToSearch(webApplicaiton, domainName);
				if (domainControllerToSearch == null)
				{
					return null;
				}
				using DirectorySearcher directorySearcher = domainControllerToSearch.GetDirectorySearcher();
				directorySearcher.SearchScope = SearchScope.Base;
				ResultPropertyCollection properties = directorySearcher.FindOne().Properties;
				return SPLDAP.GetObjectProp(properties, propertyName);
			}
		}
		catch
		{
			throw;
		}
	}

	internal static string SummarizeText(string text, int maxLength)
	{
		if (string.IsNullOrEmpty(text) || text.Length <= maxLength)
		{
			return text;
		}
		StringBuilder stringBuilder = new StringBuilder();
		int num = 0;
		while (num < maxLength || (num < text.Length && !char.IsWhiteSpace(text[num])))
		{
			stringBuilder.Append(text[num++]);
		}
		stringBuilder.Append("...");
		return stringBuilder.ToString();
	}

	internal static string ComputeStreamHash(Stream stream)
	{
		if (stream == null)
		{
			throw new ArgumentNullException();
		}
		byte[] inArray = null;
		using (MD5HashProvider mD5HashProvider = new MD5HashProvider())
		{
			inArray = mD5HashProvider.GetHash(stream);
		}
		return Convert.ToBase64String(inArray);
	}

	internal static string ComputeFileHash(string filePath)
	{
		FileStream fileStream = null;
		string text = null;
		try
		{
			FileIOPermission fileIOPermission = new FileIOPermission(FileIOPermissionAccess.Read, filePath);
			fileIOPermission.Assert();
			using (SecurityContext.RevertToSelf())
			{
				try
				{
					fileStream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read);
					return ComputeStreamHash(fileStream);
				}
				finally
				{
					fileStream?.Close();
				}
			}
		}
		catch
		{
			throw;
		}
	}

	internal static string SubstituteArgumentValues(string format, params object[] values)
	{
		for (int i = 0; i < values.Length; i++)
		{
			string oldValue = "%" + (i + 1).ToString(CultureInfo.InvariantCulture);
			format = format.Replace(oldValue, values[i].ToString());
		}
		return format;
	}

	internal static bool CopySideBySideFiles(string logFile)
	{
		SPServerProductInfo sPServerProductInfo = SPServerProductInfo.DetectLocalProductVersions();
		List<string> products = sPServerProductInfo.Products;
		Version version = new Version();
		foreach (string item in products)
		{
			SPProduct singleProductInfo = sPServerProductInfo.GetSingleProductInfo(item);
			List<string> patchableUnitDisplayNames = singleProductInfo.PatchableUnitDisplayNames;
			if (patchableUnitDisplayNames == null || patchableUnitDisplayNames.Count == 0)
			{
				continue;
			}
			foreach (string item2 in patchableUnitDisplayNames)
			{
				List<SPPatchableUnitInfo> patchableUnitInfoByDisplayName = singleProductInfo.GetPatchableUnitInfoByDisplayName(item2);
				if (patchableUnitInfoByDisplayName == null || patchableUnitInfoByDisplayName.Count == 0)
				{
					continue;
				}
				foreach (SPPatchableUnitInfo item3 in patchableUnitInfoByDisplayName)
				{
					if (item3 != null && item3.LatestPatch != null)
					{
						version = ((item3.LatestPatch.Version > version) ? item3.LatestPatch.Version : version);
					}
				}
			}
		}
		string empty = string.Empty;
		if (version.Build > 0)
		{
			empty = version.ToString();
			try
			{
				ULS.SendTraceTag(7612105u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Attempting to copy SideBySide files.");
				string currentGenericSetupPath = GetCurrentGenericSetupPath("TEMPLATE\\LAYOUTS");
				if (!string.IsNullOrEmpty(currentGenericSetupPath))
				{
					RemoveOldSideBySideFolders(currentGenericSetupPath);
				}
				string text = string.Format(CultureInfo.InvariantCulture, "\"{0}\"", new object[1] { currentGenericSetupPath });
				string text2 = string.Format(CultureInfo.InvariantCulture, "\"{0}\\{1}\"", new object[2] { currentGenericSetupPath, empty });
				string text3 = string.Format(CultureInfo.InvariantCulture, "*.js *.css *.htm");
				string text4 = string.Format(CultureInfo.InvariantCulture, "/s");
				string text5 = string.Format(CultureInfo.InvariantCulture, "/xd {0}", new object[1] { text2 });
				string sideBySideToken = SPWebService.ContentService.SideBySideToken;
				if (!string.IsNullOrEmpty(sideBySideToken))
				{
					text5 = string.Format(CultureInfo.InvariantCulture, "{0} \"{1}\\{2}\"", new object[3] { text5, currentGenericSetupPath, sideBySideToken });
				}
				string text6 = string.Format(CultureInfo.InvariantCulture, "/log:\"{0}\"", new object[1] { logFile });
				string strArguments = string.Format(CultureInfo.InvariantCulture, "{0} {1} {2} {3} {4} {5}", text, text2, text3, text4, text5, text6);
				int num = SPAdministrationServiceUtilities.RunCommand("Robocopy.exe", strArguments, new TimeSpan(0, 0, 300));
				if (num > 8 || num < 0)
				{
					ULS.SendTraceTag(7612106u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Copy SideBySide files returned with the error code {0}", num.ToString());
					return false;
				}
				ULS.SendTraceTag(7612107u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Copy SideBySide files finished with no error {0}", num.ToString());
				return true;
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(7612108u, ULSCat.msoulscat_WSS_General, ex, "The following exception was thrown while trying to copy SideBySide files: {0}", ex.ToString());
			}
			return false;
		}
		ULS.SendTraceTag(7612104u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Failed to get latest patch version, returned version is {0}", version.ToString());
		return false;
	}

	private static void RemoveOldSideBySideFolders(string layoutsfolderPath)
	{
		try
		{
			string sideBySideToken = SPWebService.ContentService.SideBySideToken;
			DirectoryInfo directoryInfo = new DirectoryInfo(layoutsfolderPath);
			DirectoryInfo[] directories = directoryInfo.GetDirectories();
			foreach (DirectoryInfo directoryInfo2 in directories)
			{
				if (SPWebService.IsSideBySideTokenPattern(directoryInfo2.Name) && !string.Equals(directoryInfo2.Name, sideBySideToken, StringComparison.OrdinalIgnoreCase))
				{
					directoryInfo2.Delete(recursive: true);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(7685076u, ULSCat.msoulscat_WSS_General, ex, "The following exception was thrown while trying to remove old SideBySide folders: {0}", ex.ToString());
		}
	}

	internal static string MakeLayoutsUrl(string layoutsRelativeUrl, string sideBySideToken, bool localizable)
	{
		return MakeLayoutsUrlCore(SPControl.GetContextWeb(HttpContext.Current), layoutsRelativeUrl, sideBySideToken, webRelative: false, localizable, Thread.CurrentThread.CurrentUICulture.LCID);
	}

	internal static string MakeLayoutsUrlCore(SPWeb web, string layoutsRelativeUrl, string sideBySideToken, bool webRelative, bool localizable, int lcid = 0, int desiredVersion = 0)
	{
		if (string.IsNullOrEmpty(layoutsRelativeUrl))
		{
			throw new ArgumentNullException("layoutsRelativeUrl");
		}
		if (layoutsRelativeUrl.IndexOf('?') >= 0)
		{
			throw new SPException(SPResource.GetString("UrlContainsIllegalChar", layoutsRelativeUrl, '?'));
		}
		StringBuilder stringBuilder = new StringBuilder();
		if (web != null && webRelative)
		{
			string serverRelativeUrl = web.ServerRelativeUrl;
			stringBuilder.Append(serverRelativeUrl);
			if (!serverRelativeUrl.EndsWith("/", StringComparison.Ordinal))
			{
				stringBuilder.Append("/");
			}
			if (desiredVersion == 0)
			{
				stringBuilder.Append(GetLayoutsFolder(web.Site) + "/");
			}
			else
			{
				stringBuilder.Append(GetLayoutsFolder(desiredVersion) + "/");
			}
		}
		else if (desiredVersion != 0)
		{
			stringBuilder.Append("/" + GetLayoutsFolder(desiredVersion) + "/");
		}
		else if (web != null)
		{
			stringBuilder.Append("/" + GetLayoutsFolder(web.Site) + "/");
		}
		else
		{
			stringBuilder.Append(LAYOUTS_LATESTVERSION);
		}
		if (!string.IsNullOrEmpty(sideBySideToken))
		{
			stringBuilder.Append(sideBySideToken);
			stringBuilder.Append("/");
		}
		if (localizable)
		{
			stringBuilder.Append((lcid == 0) ? Thread.CurrentThread.CurrentUICulture.LCID.ToString(CultureInfo.InvariantCulture) : lcid.ToString(CultureInfo.InvariantCulture));
			stringBuilder.Append("/");
		}
		stringBuilder.Append(layoutsRelativeUrl);
		return stringBuilder.ToString();
	}

	internal static bool IsScriptResourceReference(string name)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		if (!name.EndsWith(".resx", StringComparison.OrdinalIgnoreCase))
		{
			return name.ToLowerInvariant().Contains(".resx?");
		}
		return true;
	}

	internal static bool IsAxdReference(string name)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		return name.StartsWith("/ScriptResource.axd", StringComparison.OrdinalIgnoreCase);
	}

	internal static bool IsLayoutsUrl(string name)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		int num = name.IndexOf("/_layouts/", StringComparison.OrdinalIgnoreCase);
		int num2 = name.IndexOf("?", StringComparison.Ordinal);
		if (num > -1)
		{
			if (num >= num2)
			{
				return num2 == -1;
			}
			return true;
		}
		return false;
	}

	internal static bool IsLayoutsImagesUrl(string name)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		int num = name.IndexOf(ContextLayoutsFolder + "/images", StringComparison.OrdinalIgnoreCase);
		int num2 = name.IndexOf("?", StringComparison.Ordinal);
		if (num > -1)
		{
			if (num >= num2)
			{
				return num2 == -1;
			}
			return true;
		}
		return false;
	}

	internal static string GetScriptResourceReferenceFilename(string name)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		int num = name.IndexOf(".resx", 0, StringComparison.OrdinalIgnoreCase);
		if (num < 0)
		{
			throw new ArgumentException();
		}
		return name.Substring(0, num + 5);
	}

	internal static IEnumerable<string> GetScriptResourceReferenceSections(string name)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		if (name.EndsWith(".resx", StringComparison.OrdinalIgnoreCase))
		{
			return new string[0];
		}
		Match match = Regex.Match(name, "^.*\\.resx\\?(\\w+(?:,\\w+)*)$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
		if (!match.Success)
		{
			throw new ArgumentException();
		}
		return match.Groups[1].Value.Split(',').Distinct();
	}

	private static string BuildResxNameForCulture(string resxName, CultureInfo cultureInfo)
	{
		string text = resxName.Substring(0, resxName.IndexOf(".resx", 0, StringComparison.OrdinalIgnoreCase));
		return Path.Combine(GetCurrentGenericSetupPath("Resources"), text + "." + cultureInfo.Name + ".resx");
	}

	private static string GetResxFileHash(string resxName, CultureInfo cultureInfo)
	{
		string key = ("resx/" + cultureInfo.Name + "/" + resxName).ToUpperInvariant();
		string text = s_layoutsFileHashCache[key];
		if (text == null)
		{
			try
			{
				text = ComputeFileHash(BuildResxNameForCulture(resxName, cultureInfo));
			}
			catch (IOException)
			{
			}
			s_layoutsFileHashCache[key] = text;
		}
		return text;
	}

	private static void FindResxFile(string resxName, IEnumerable<CultureInfo> cultures, out CultureInfo chosenCulture, out string fileHash)
	{
		chosenCulture = null;
		fileHash = null;
		foreach (CultureInfo culture in cultures)
		{
			fileHash = GetResxFileHash(resxName, culture);
			if (!string.IsNullOrEmpty(fileHash))
			{
				chosenCulture = culture;
				break;
			}
		}
		if (string.IsNullOrEmpty(fileHash))
		{
			throw new SPException(SPResource.GetString("CannotMakeBrowserCacheSafeResourceUrl", resxName, EnumerableToString(from culture in cultures.Distinct()
				select BuildResxNameForCulture(resxName, culture), ",")));
		}
	}

	public static string MakeBrowserCacheSafeScriptResourceUrl(string resxName)
	{
		return MakeBrowserCacheSafeScriptResourceUrl(resxName, null);
	}

	internal static string MakeBrowserCacheSafeScriptResourceUrl(string resxName, string sideBySideToken)
	{
		if (string.IsNullOrEmpty(resxName))
		{
			throw new ArgumentNullException("resxName");
		}
		if (!IsScriptResourceReference(resxName))
		{
			throw new ArgumentException();
		}
		IEnumerable<string> scriptResourceReferenceSections = GetScriptResourceReferenceSections(resxName);
		string text = resxName.Substring(0, resxName.IndexOf(".resx", 0, StringComparison.OrdinalIgnoreCase));
		ResxScriptxInfo resxScriptxInfo = GetResxScriptxInfo(text);
		ValidateScriptxSectionParameters(text, resxScriptxInfo, scriptResourceReferenceSections);
		CultureInfo cultureInfo = new CultureInfo(SPRegionalSettings.GlobalServerLanguage.LCID);
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		CultureInfo[] cultures = ((contextWeb == null) ? new CultureInfo[2]
		{
			Thread.CurrentThread.CurrentUICulture,
			cultureInfo
		} : new CultureInfo[3]
		{
			Thread.CurrentThread.CurrentUICulture,
			contextWeb.LanguageCulture,
			cultureInfo
		});
		FindResxFile(resxName, cultures, out var chosenCulture, out var fileHash);
		string text2 = ((contextWeb == null) ? LAYOUTS_LATESTVERSION : ("/" + GetLayoutsFolder(contextWeb.Site) + "/"));
		bool flag = false;
		if (ContextCompatibilityLevel >= 15 && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.ResxJs))
		{
			string path = GetCurrentGenericSetupPath("TEMPLATE\\LAYOUTS");
			if (!string.IsNullOrEmpty(sideBySideToken))
			{
				path = Path.Combine(path, sideBySideToken);
			}
			path = Path.Combine(path, chosenCulture.LCID.ToString(CultureInfo.InvariantCulture));
			string text3 = Path.Combine(path, text + ".js");
			flag = IsPathSubsumed(text3, path) && System.IO.File.Exists(text3);
		}
		if (flag)
		{
			return MakeBrowserCacheSafeLayoutsUrl(text.ToLowerInvariant() + ".js", sideBySideToken, localizable: true);
		}
		return text2 + "ScriptResx.ashx?culture=" + SPHttpUtility.UrlKeyValueEncode(chosenCulture.Name.ToLowerInvariant()) + "&name=" + SPHttpUtility.UrlKeyValueEncode(text) + "&rev=" + SPHttpUtility.UrlKeyValueEncode(fileHash) + ((!scriptResourceReferenceSections.Any()) ? string.Empty : ("&sections=" + SPHttpUtility.UrlKeyValueEncode(EnumerableToString(scriptResourceReferenceSections, ","))));
	}

	internal static ResxScriptxInfo GetResxScriptxInfo(string resxBaseName)
	{
		string key = "SCRIPTXINFO:" + resxBaseName.ToUpperInvariant();
		ResxScriptxInfo resxScriptxInfo = (ResxScriptxInfo)HttpContext.Current.Cache[key];
		if (resxScriptxInfo == null)
		{
			resxScriptxInfo = new ResxScriptxInfo();
			string text = Path.Combine(GetCurrentGenericSetupPath("Resources"), resxBaseName + ".resx.scriptx");
			Uri uri = new Uri(GetCurrentGenericSetupPath("Resources"));
			Uri uri2 = new Uri(GetCurrentGenericSetupPath("CONFIG\\Resources"));
			Uri uri3 = new Uri(GetCurrentGenericSetupPath("CONFIG\\AdminResources"));
			Uri uri4 = new Uri(GetCurrentGenericSetupPath("Template"));
			Uri uri5 = new Uri(text);
			if (!uri.IsBaseOf(uri5) && !uri2.IsBaseOf(uri5) && !uri3.IsBaseOf(uri5) && !uri4.IsBaseOf(uri5))
			{
				throw new InvalidOperationException();
			}
			try
			{
				using (SecurityContext.RevertToSelf())
				{
					resxScriptxInfo.FilePresent = System.IO.File.Exists(text);
					if (resxScriptxInfo.FilePresent)
					{
						XDocument xDocument = XDocument.Load(text);
						xDocument.Validate(ScriptxSchemaSet, null);
						string ns = "{http://schemas.microsoft.com/sharepoint/resxscriptx}";
						resxScriptxInfo.FilePresent = true;
						resxScriptxInfo.JustCached = true;
						resxScriptxInfo.LastModified = GetLastModifiedTime(text);
						resxScriptxInfo.CamelCaseIdentifiers = (bool?)xDocument.Root.Attribute("shouldCamelCaseIdentifiers") == true;
						resxScriptxInfo.JavascriptClassName = (string)xDocument.Root.Attribute("javascriptClassName");
						resxScriptxInfo.SectionInfo = (from elem in xDocument.Root.Elements()
							where elem.Name.LocalName == "section"
							select elem).ToDictionary((XElement elem) => elem.Attribute("id").Value, (XElement elem) => new ScriptxSectionInfo
						{
							AllTokens = (elem.Element(ns + "allTokens") != null),
							Tokens = from el in elem.Elements(ns + "token")
								select el.Value
						});
					}
				}
			}
			catch (XmlSchemaValidationException innerEx)
			{
				throw new SPException(SPResource.GetString("XmlFailedXsdValidation", text, "ResxScriptx.xsd"), innerEx);
			}
			catch (Exception)
			{
				throw;
			}
			HttpContext.Current.Cache.Insert(key, resxScriptxInfo, new CacheDependency(text));
		}
		else
		{
			resxScriptxInfo.JustCached = false;
		}
		return resxScriptxInfo;
	}

	internal static ResxInfo GetResxInfo(string resxBaseName, string cultureName)
	{
		string key = "RESXINFO:" + cultureName.ToUpperInvariant() + "/" + resxBaseName.ToUpperInvariant();
		ResxInfo resxInfo = (ResxInfo)HttpContext.Current.Cache[key];
		if (resxInfo == null)
		{
			resxInfo = new ResxInfo();
			string text = Path.Combine(GetCurrentGenericSetupPath("Resources"), resxBaseName + "." + cultureName + ".resx");
			ResxScriptxInfo resxScriptxInfo = GetResxScriptxInfo(resxBaseName);
			try
			{
				using (SecurityContext.RevertToSelf())
				{
					resxInfo.FilePresent = System.IO.File.Exists(text);
					if (resxInfo.FilePresent)
					{
						XDocument xDocument = XDocument.Load(text);
						IEnumerable<XElement> source = xDocument.Root.Elements("data");
						if (!resxScriptxInfo.IncludeAllTokens(null))
						{
							HashSet<string> referencedTokens = new HashSet<string>(resxScriptxInfo.SectionInfo.SelectMany((KeyValuePair<string, ScriptxSectionInfo> kvpair) => kvpair.Value.Tokens));
							source = source.Where((XElement elem) => referencedTokens.Contains(elem.Attribute("name").Value)).ToArray();
						}
						resxInfo.FilePresent = true;
						resxInfo.JavascriptClassName = GetResHeaderElementFromResxDocument(xDocument, "classFullName");
						resxInfo.LastModified = GetLastModifiedTime(text);
						resxInfo.TokenValues = source.ToDictionary((XElement elem) => elem.Attribute("name").Value, (XElement elem) => elem.Element("value").Value);
					}
				}
			}
			catch (Exception)
			{
				throw;
			}
			if (resxInfo.FilePresent && resxInfo.TokenValues != null && SPResourceManager.LoadDls())
			{
				CultureInfo culture = new CultureInfo(cultureName);
				SPResourceManager sPResourceManager = new SPResourceManager("Resources." + resxBaseName, typeof(SPUtility).Assembly);
				string[] array = resxInfo.TokenValues.Keys.ToArray();
				string[] array2 = array;
				foreach (string text2 in array2)
				{
					string value = resxInfo.TokenValues[text2];
					if (sPResourceManager.OverrideString(text2, culture, ref value))
					{
						resxInfo.TokenValues[text2] = value;
					}
				}
			}
			HttpContext.Current.Cache.Insert(key, resxInfo, new CacheDependency(text));
		}
		return resxInfo;
	}

	internal static void ValidateScriptxSectionParameters(string resxBaseName, ResxScriptxInfo scriptxInfo, IEnumerable<string> sections)
	{
		string text = resxBaseName + ".resx.scriptx";
		string text2 = resxBaseName + ".resx.scriptx";
		if (!sections.Any() && scriptxInfo.FilePresent)
		{
			throw new SPException(SPResource.GetString("SectionsSupportedNotSpecified", text, text2));
		}
		if (sections.Any() && !scriptxInfo.FilePresent)
		{
			throw new SPException(SPResource.GetString("SectionsSpecifiedNotSupported", text, text2));
		}
		string[] array = sections.Where((string section) => !scriptxInfo.SectionInfo.ContainsKey(section)).ToArray();
		if (array.Any())
		{
			throw new SPException(SPResource.GetString("ResxSectionNotFound", SPHttpUtility.HtmlEncode(EnumerableToString(array, ",")), text2));
		}
	}

	internal static void ValidateScriptxTokenReferences(string resxBaseName, ResxScriptxInfo scriptxInfo, ResxInfo resxInfo)
	{
		if (scriptxInfo.FilePresent)
		{
			string[] array = (from token in scriptxInfo.SectionInfo.SelectMany((KeyValuePair<string, ScriptxSectionInfo> kvpair) => kvpair.Value.Tokens)
				where !resxInfo.TokenValues.ContainsKey(token)
				select token).ToArray();
			if (array.Any())
			{
				throw new SPException(SPResource.GetString("ResourceTokenNotFound", EnumerableToString(array, ","), resxBaseName + ".resx.scriptx", resxBaseName + ".resx"));
			}
		}
	}

	private static DateTime GetLastModifiedTime(string fileFullPath)
	{
		DateTime lastWriteTimeUtc = System.IO.File.GetLastWriteTimeUtc(fileFullPath);
		return new DateTime(lastWriteTimeUtc.Year, lastWriteTimeUtc.Month, lastWriteTimeUtc.Day, lastWriteTimeUtc.Hour, lastWriteTimeUtc.Minute, 0, DateTimeKind.Utc);
	}

	private static string GetResHeaderElementFromResxDocument(XDocument xd, string name)
	{
		string text = xd.XPathSelectElement("root/resheader[@name='" + name + "']")?.Value;
		if (!string.IsNullOrEmpty(text))
		{
			return text;
		}
		return null;
	}

	private static string GetSideBySideTokenFromContext()
	{
		string empty = string.Empty;
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.FixForSideBySideTokenLoadException))
		{
			return SPContext.Current.Site.WebApplication.WebService.SideBySideToken;
		}
		if (!SPContext.IsCurrentContextInitialized)
		{
			ULS.SendTraceTag(6825178u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPContext is not intialized.");
			return string.Empty;
		}
		if (SPContext.Current == null)
		{
			ULS.SendTraceTag(6825179u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPContext is null.");
			return string.Empty;
		}
		if (SPContext.Current.Site == null)
		{
			ULS.SendTraceTag(6825180u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPContext has no SPSite.");
			return string.Empty;
		}
		if (null == SPContext.Current.Site.WebApplication)
		{
			ULS.SendTraceTag(6825181u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPContext's SPSite has null SPWebApplication.");
			return string.Empty;
		}
		if (null == SPContext.Current.Site.WebApplication.WebService)
		{
			ULS.SendTraceTag(6825182u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPContext's SPWebApplication has null SPWebService.");
			return string.Empty;
		}
		if (string.IsNullOrEmpty(SPContext.Current.Site.WebApplication.WebService.SideBySideToken))
		{
			ULS.SendTraceTag(6825183u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SideBySideToken is null or empty for the SPWebService.");
			return string.Empty;
		}
		ULS.SendTraceTag(6825184u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Using SideBySideToken from SPWebService.");
		return SPContext.Current.Site.WebApplication.WebService.SideBySideToken;
	}

	internal static bool UseCdnForCss()
	{
		if (ThemingUtils.UseClientSideTheming && IsCdnEnabled() && EnableSideBySide && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.CdnCss))
		{
			int majorVersion;
			double minorVersion;
			if (HttpContext.Current != null)
			{
				return !IEVersion(HttpContext.Current.Request, out majorVersion, out minorVersion);
			}
			return true;
		}
		return false;
	}

	internal static bool IsCdnEnabled()
	{
		if (ContextCompatibilityLevel >= 15 && EnableCdn && !string.IsNullOrEmpty(CdnPrefix))
		{
			if (-1 != CdnPrefix.IndexOf("static", StringComparison.OrdinalIgnoreCase))
			{
				return !string.IsNullOrEmpty(SideBySideToken);
			}
			return true;
		}
		return false;
	}

	private static bool UsingStaticCdnPrefix()
	{
		if (!string.IsNullOrEmpty(CdnPrefix))
		{
			return CdnPrefix.IndexOf("static", StringComparison.OrdinalIgnoreCase) >= 0;
		}
		return false;
	}

	internal static bool IsCDNResourceServerRelativeUrl(string serverRelativelayoutsUrl)
	{
		if (string.IsNullOrEmpty(serverRelativelayoutsUrl))
		{
			return false;
		}
		serverRelativelayoutsUrl = SPHttpUtility.UrlPathDecode(serverRelativelayoutsUrl, allowHashParameter: false);
		if (!serverRelativelayoutsUrl.StartsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			return false;
		}
		if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU24) && UsingStaticCdnPrefix() && (!EnableSideBySide || string.IsNullOrEmpty(SideBySideToken) || serverRelativelayoutsUrl.IndexOf(SideBySideToken, StringComparison.OrdinalIgnoreCase) <= -1))
		{
			ULS.SendTraceTag(8413974u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Static CDN is on, but server relative URL [{0}] doesn't contain SideBySideToken [{1}], so this URL is not eligible as CDN resource server relative URL", serverRelativelayoutsUrl, SideBySideToken);
			return false;
		}
		string empty = string.Empty;
		try
		{
			empty = Path.GetFileName(serverRelativelayoutsUrl);
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(7685077u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Failed to get file name for URL [{0}], Exception: {1}", serverRelativelayoutsUrl, ex.ToString());
			return false;
		}
		if (!string.IsNullOrEmpty(empty) && -1 == empty.IndexOf("/blank.js?", StringComparison.OrdinalIgnoreCase))
		{
			if (empty.IndexOf(".js", StringComparison.OrdinalIgnoreCase) <= 0 && empty.IndexOf(".css", StringComparison.OrdinalIgnoreCase) <= 0 && empty.IndexOf(".htm", StringComparison.OrdinalIgnoreCase) <= 0)
			{
				return empty.IndexOf(".html", StringComparison.OrdinalIgnoreCase) > 0;
			}
			return true;
		}
		return false;
	}

	internal static string NormalizeCssLayoutsUrlIfAppropriate(string layoutsUrl)
	{
		if (!UseCdnForCss() || string.IsNullOrEmpty(layoutsUrl) || layoutsUrl.IndexOf(".css", StringComparison.InvariantCultureIgnoreCase) < 0)
		{
			return layoutsUrl;
		}
		int num = layoutsUrl.IndexOf("?", StringComparison.InvariantCultureIgnoreCase);
		string text = layoutsUrl;
		string text2 = string.Empty;
		if (num >= 0)
		{
			text = layoutsUrl.Substring(0, num);
			text2 = layoutsUrl.Substring(num);
		}
		return text.ToLower(CultureInfo.InvariantCulture) + text2;
	}

	internal static string TransformLayoutsUrlToCdnUrlIfAppropriate(string layoutsUrl)
	{
		if (IsCdnEnabled() && !string.IsNullOrEmpty(layoutsUrl) && IsLayoutsUrl(layoutsUrl) && IsCDNResourceServerRelativeUrl(layoutsUrl))
		{
			return SPAlternateUrl.ContextUri.Scheme + "://" + CdnPrefix + NormalizeCssLayoutsUrlIfAppropriate(layoutsUrl);
		}
		return layoutsUrl;
	}

	private static string GetFilePathForLocalizedLayoutsUrl(ref int lcidUI, string name, string sideBySideToken, int desiredVersion)
	{
		string text = GetVersionedGenericSetupPath("Template\\layouts", desiredVersion) + "/";
		if (!string.IsNullOrEmpty(sideBySideToken))
		{
			text = text + sideBySideToken + "/";
		}
		string result = string.Empty;
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		int[] array = ((contextWeb == null || !contextWeb.Exists) ? new int[3]
		{
			lcidUI,
			SPRegionalSettings.GlobalServerLanguage.LCID,
			0
		} : new int[4]
		{
			lcidUI,
			(int)contextWeb.Language,
			SPRegionalSettings.GlobalServerLanguage.LCID,
			0
		});
		for (int i = 0; i < array.Count(); i++)
		{
			string text2 = text + ((array[i] == 0) ? "" : (array[i].ToString(CultureInfo.InvariantCulture) + "/")) + name;
			if (System.IO.File.Exists(text2))
			{
				lcidUI = array[i];
				result = text2;
				break;
			}
			ULS.SendTraceTag(1869522u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Cannot find requested file: '{0}'", text2);
			if (i == array.Count() - 1)
			{
				throw new ArgumentException();
			}
		}
		return result;
	}

	internal static int GetHashCodeForActiveFeatures(SPWeb spweb)
	{
		return spweb.Features.Hash ^ spweb.Site.Features.Hash ^ spweb.Site.WebApplication.Features.Hash ^ spweb.Site.WebApplication.WebService.Features.Hash;
	}

	internal static bool IsGuid(string strId)
	{
		if (string.IsNullOrEmpty(strId))
		{
			return false;
		}
		strId = strId.Trim();
		bool flag = false;
		if (strId.Length < 32)
		{
			return false;
		}
		if (strId.Contains("x") || strId.Contains("X"))
		{
			strId = strId.Replace(" ", "");
			return Regex.IsMatch(strId, "^\\{0[x|X][a-fA-F\\d]{8},(0[x|X][a-fA-F\\d]{4},){2}\\{(0[x|X][a-fA-F\\d]{2},){7}0[x|X][a-fA-F\\d]{2}\\}\\}$", RegexOptions.Compiled);
		}
		return Regex.IsMatch(strId, "^([a-fA-F\\d]{8}-([a-fA-F\\d]{4}-){3}[a-fA-F\\d]{12}|\\([a-fA-F\\d]{8}-([a-fA-F\\d]{4}-){3}[a-fA-F\\d]{12}\\)|\\{[a-fA-F\\d]{8}-([a-fA-F\\d]{4}-){3}[a-fA-F\\d]{12}\\}|[a-fA-F\\d]{32})$", RegexOptions.Compiled);
	}

	internal static bool TryParseGuid(string convertToGuid, out Guid guid)
	{
		guid = Guid.Empty;
		if (string.IsNullOrEmpty(convertToGuid) || !IsGuid(convertToGuid))
		{
			return false;
		}
		try
		{
			guid = new Guid(convertToGuid);
		}
		catch (ArgumentNullException)
		{
			return false;
		}
		catch (FormatException)
		{
			return false;
		}
		catch (OverflowException)
		{
			return false;
		}
		return true;
	}

	internal static string FormatGuid(Guid guid)
	{
		string text = null;
		try
		{
			text = guid.ToString("B", CultureInfo.InvariantCulture);
			return text.ToUpper(CultureInfo.InvariantCulture);
		}
		catch (FormatException)
		{
			return string.Empty;
		}
	}

	[Obsolete]
	public static bool TestVss()
	{
		return true;
	}

	internal static string StackTraceString(int numLevelsToSkip)
	{
		return new StackTrace(numLevelsToSkip).ToString();
	}

	internal static string StackTraceString(ULSCat traceCategory)
	{
		if (ULS.ShouldTrace(traceCategory, ULSTraceLevel.Verbose))
		{
			return new StackTrace(1).ToString();
		}
		return "";
	}

	internal static string StackTraceString(ULSCat traceCategory, ULSTraceLevel level)
	{
		if (ULS.ShouldTrace(traceCategory, level))
		{
			return new StackTrace(1).ToString();
		}
		return "";
	}

	internal static string StackTraceString(ULSCat traceCategory, ULSTraceLevel level, int numLevelsToSkip)
	{
		if (ULS.ShouldTrace(traceCategory, level))
		{
			return new StackTrace(numLevelsToSkip + 1).ToString();
		}
		return "";
	}

	internal static string ExceptionTraceString(Exception e, ULSCat traceCategory)
	{
		if (e == null)
		{
			return string.Empty;
		}
		if (ULS.ShouldTrace(traceCategory, ULSTraceLevel.Verbose))
		{
			return e.StackTrace;
		}
		return string.Empty;
	}

	internal static string ExceptionTraceString(Exception e, ULSCat traceCategory, ULSTraceLevel traceLevel)
	{
		if (e == null)
		{
			return string.Empty;
		}
		if (ULS.ShouldTrace(traceCategory, traceLevel))
		{
			return e.StackTrace;
		}
		return string.Empty;
	}

	internal static string ToString(PageView pv)
	{
		return pv switch
		{
			PageView.Shared => "Shared", 
			PageView.Personal => "Personal", 
			PageView.Default => "Default", 
			_ => pv.ToString(), 
		};
	}

	internal static string ToString(SPFileLevel level)
	{
		return level switch
		{
			SPFileLevel.Published => "Published", 
			SPFileLevel.Draft => "Draft", 
			SPFileLevel.Checkout => "Checkout", 
			_ => level.ToString(), 
		};
	}

	internal static string ToString(SPControlMode mode)
	{
		return mode switch
		{
			SPControlMode.Display => "Display", 
			SPControlMode.Edit => "Edit", 
			SPControlMode.New => "New", 
			SPControlMode.Invalid => "Invalid", 
			_ => mode.ToString(), 
		};
	}

	internal static string ToString(byte[] bytes)
	{
		StringBuilder stringBuilder = new StringBuilder();
		for (int i = 0; i < bytes.Length; i++)
		{
			stringBuilder.AppendFormat("{0:X2}", bytes[i]);
		}
		return stringBuilder.ToString();
	}

	internal static string EmailSender(SPListItem listItem)
	{
		string result = null;
		if (listItem != null)
		{
			SPField fieldById = listItem.Fields.GetFieldById(SPBuiltInFieldId.EmailSender, bThrowException: false);
			if (fieldById != null)
			{
				result = listItem[SPBuiltInFieldId.EmailSender] as string;
			}
		}
		return result;
	}

	internal static bool IEVersion(HttpRequest req, out int majorVersion, out double minorVersion)
	{
		bool result = false;
		majorVersion = 0;
		minorVersion = 0.0;
		if (req != null)
		{
			HttpBrowserCapabilities browser = req.Browser;
			if (browser != null && (browser.Type.IndexOf("IE") >= 0 || browser.Type.IndexOf("InternetExplorer") >= 0) && browser.Win32)
			{
				majorVersion = browser.MajorVersion;
				minorVersion = browser.MinorVersion;
				result = true;
			}
		}
		return result;
	}

	internal static bool IsIE55Up(HttpRequest req)
	{
		bool result = false;
		if (IEVersion(req, out var majorVersion, out var minorVersion))
		{
			result = majorVersion >= 6 || (majorVersion >= 5 && minorVersion >= 0.5);
		}
		return result;
	}

	internal static bool IsAccessibilityMode(HttpRequest req)
	{
		HttpCookie httpCookie = req.Cookies["WSS_AccessibilityFeature"];
		if (httpCookie != null)
		{
			return httpCookie.Value == "true";
		}
		return false;
	}

	internal static DateTime ObjectToDateTime(object o)
	{
		if (o != null)
		{
			Type type = o.GetType();
			if (type == typeof(string))
			{
				return CreateDateTimeFromSqlString((string)o);
			}
			if (type == typeof(DateTime))
			{
				return (DateTime)o;
			}
		}
		return DateTime.MinValue;
	}

	public static Guid ObjectToGuid(object o)
	{
		if (o != null)
		{
			Type type = o.GetType();
			if (type == typeof(Guid))
			{
				return (Guid)o;
			}
			if (type == typeof(byte[]))
			{
				return new Guid((byte[])o);
			}
			if (type == typeof(string))
			{
				return new Guid((string)o);
			}
		}
		return Guid.Empty;
	}

	internal static void AppendXmlElementToXmlDocument(string xpath, XmlDocument xd, XmlNode xeNew)
	{
		string[] array = xpath.Split('/');
		XmlNode xmlNode = xd;
		for (int i = 0; i < array.Length; i++)
		{
			XmlNode xmlNode2 = xmlNode.SelectSingleNode(array[i]);
			if (xmlNode2 == null || xmlNode2.NodeType != XmlNodeType.Element)
			{
				XmlElement xmlElement = xd.CreateElement(array[i]);
				xmlNode.AppendChild(xmlElement);
				xmlNode = xmlElement;
			}
			else
			{
				xmlNode = xmlNode2;
			}
		}
		xmlNode.AppendChild(xeNew);
	}

	internal static void AppendXmlElementToXmlDocument(string xpath, XmlDocument xd, string xml)
	{
		XmlDocumentFragment xmlDocumentFragment = xd.CreateDocumentFragment();
		xmlDocumentFragment.InnerXml = xml;
		AppendXmlElementToXmlDocument(xpath, xd, xmlDocumentFragment);
	}

	/// <param name="page"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static bool IsClientValid(Page page)
	{
		if (page == null)
		{
			throw new ArgumentNullException("page");
		}
		try
		{
			if (page != null && page.Response != null)
			{
				return page.Response.IsClientConnected;
			}
		}
		catch (HttpException)
		{
			return false;
		}
		return true;
	}

	/// <param name="page"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void StopRequestIfClientIsNotValid(Page page)
	{
		if (page == null)
		{
			throw new ArgumentNullException("page");
		}
		try
		{
			if (!IsClientValid(page) && page.Response != null)
			{
				page.Response.End();
			}
		}
		catch (HttpException)
		{
		}
	}

	/// <param name="perm"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ObsoleteType)]
	public static SPBasePermissions ConvertSPRightsToSPBasePermissions(SPRights perm)
	{
		return SecurityUpgrade.ConvertSPRightsToSPBasePermissions(perm, bDontRevoke: false);
	}

	internal static bool IsPathSubsumed(string pathSubsumed, string pathSubsumer)
	{
		new FileIOPermission(FileIOPermissionAccess.Read | FileIOPermissionAccess.PathDiscovery, pathSubsumer).Assert();
		string value;
		try
		{
			DirectoryInfo directoryInfo = new DirectoryInfo(pathSubsumer);
			value = directoryInfo.FullName.ToLowerInvariant();
		}
		finally
		{
			CodeAccessPermission.RevertAssert();
		}
		new FileIOPermission(FileIOPermissionAccess.Read | FileIOPermissionAccess.PathDiscovery, pathSubsumed).Assert();
		string text;
		try
		{
			DirectoryInfo directoryInfo2 = new DirectoryInfo(pathSubsumed);
			text = directoryInfo2.FullName.ToLowerInvariant();
		}
		finally
		{
			CodeAccessPermission.RevertAssert();
		}
		return text.StartsWith(value);
	}

	public static int UrlSubsumes(Uri uriSubsumed, Uri uriSubsumer, bool caseSensitive)
	{
		string pathAndQuery = uriSubsumed.PathAndQuery;
		string pathAndQuery2 = uriSubsumer.PathAndQuery;
		int num = uriSubsumed.OriginalString.IndexOf(pathAndQuery, StringComparison.OrdinalIgnoreCase);
		if (!uriSubsumed.Scheme.Equals(uriSubsumer.Scheme, StringComparison.OrdinalIgnoreCase) || uriSubsumed.Port != uriSubsumer.Port || !uriSubsumed.Host.Equals(uriSubsumer.Host, StringComparison.OrdinalIgnoreCase))
		{
			return -1;
		}
		if (string.IsNullOrEmpty(pathAndQuery2))
		{
			if (!string.IsNullOrEmpty(pathAndQuery))
			{
				return num;
			}
			return uriSubsumed.OriginalString.Length;
		}
		if (string.IsNullOrEmpty(pathAndQuery) || pathAndQuery2.Length > pathAndQuery.Length || (caseSensitive && !pathAndQuery2.Equals(pathAndQuery.Substring(0, pathAndQuery2.Length))) || (!caseSensitive && !pathAndQuery2.Equals(pathAndQuery.Substring(0, pathAndQuery2.Length), StringComparison.OrdinalIgnoreCase)))
		{
			return -1;
		}
		if (pathAndQuery2.Length < pathAndQuery.Length && !pathAndQuery2.EndsWith("/", StringComparison.OrdinalIgnoreCase) && pathAndQuery[pathAndQuery2.Length] != '/')
		{
			return -1;
		}
		return num + pathAndQuery2.Length;
	}

	public static bool FastUrlSubsumes(Uri uriSubsumed, Uri uriSubsumer)
	{
		return FastUrlSubsumes(uriSubsumed, uriSubsumer, caseSensitive: true);
	}

	public static bool FastUrlSubsumes(Uri uriSubsumed, Uri uriSubsumer, bool caseSensitive)
	{
		if (uriSubsumed.IsAbsoluteUri || uriSubsumer.IsAbsoluteUri)
		{
			return false;
		}
		string originalString = uriSubsumer.OriginalString;
		string originalString2 = uriSubsumed.OriginalString;
		if (originalString2.Length < originalString.Length)
		{
			return false;
		}
		if (caseSensitive ? originalString.Equals(originalString2.Substring(0, originalString.Length)) : originalString.Equals(originalString2.Substring(0, originalString.Length), StringComparison.OrdinalIgnoreCase))
		{
			if (originalString2.Length != originalString.Length && originalString2[originalString.Length] != '/')
			{
				if (originalString2[originalString.Length - 1] == '/')
				{
					return originalString[originalString.Length - 1] == '/';
				}
				return false;
			}
			return true;
		}
		return false;
	}

	public static Uri RebaseUri(Uri oldBaseUri, Uri newBaseUri, Uri originalUri)
	{
		if (!oldBaseUri.IsAbsoluteUri || !newBaseUri.IsAbsoluteUri || !originalUri.IsAbsoluteUri)
		{
			return null;
		}
		Uri uri = oldBaseUri.MakeRelativeUri(originalUri);
		return new Uri(ConcatUrls(newBaseUri.OriginalString, SPHttpUtility.UrlPathDecode(uri.OriginalString, allowHashParameter: true)));
	}

	internal static Uri RebaseWebUrl(Uri linkUri, SPWeb web, string baseUrl)
	{
		Uri result = linkUri;
		Uri uri = new Uri(web.Url + (web.Url.EndsWith("/", StringComparison.OrdinalIgnoreCase) ? "" : "/"));
		string serverRelativeUrl = web.ServerRelativeUrl;
		Uri uri2 = new Uri(baseUrl + (baseUrl.EndsWith("/", StringComparison.OrdinalIgnoreCase) ? "" : "/"));
		string pathAndQuery = uri2.PathAndQuery;
		if (linkUri.IsAbsoluteUri)
		{
			if (UrlSubsumes(linkUri, uri2, caseSensitive: false) != -1 && UrlSubsumes(linkUri, uri, caseSensitive: false) == -1)
			{
				result = RebaseUri(uri2, uri, linkUri);
			}
		}
		else if (FastUrlSubsumes(linkUri, new Uri(pathAndQuery, UriKind.Relative), caseSensitive: false) && !FastUrlSubsumes(linkUri, new Uri(serverRelativeUrl, UriKind.Relative), caseSensitive: false))
		{
			string text = serverRelativeUrl;
			if (pathAndQuery.EndsWith("/", StringComparison.OrdinalIgnoreCase))
			{
				text += "/";
			}
			text += linkUri.OriginalString.Substring(pathAndQuery.Length);
			result = new Uri(text, UriKind.Relative);
		}
		return result;
	}

	/// <param name="input"></param>
	/// <param name="folderUrl"></param>
	public static string ConvertHtmlLinkToWikiLink(string input, string folderUrl)
	{
		return SPWikiUtility.ConvertHtmlLinkToWikiLink(input, null, folderUrl, compatibility: true);
	}

	public static string ConvertHtmlLinkToWikiLink(string input, SPList list)
	{
		return SPWikiUtility.ConvertHtmlLinkToWikiLink(input, list, null, compatibility: false);
	}

	public static string ConvertWikiLinkToHtmlLink(string input, string folderUrl)
	{
		return SPWikiUtility.ConvertWikiLinkToHtmlLink(input, null, folderUrl, compatibility: true);
	}

	public static string ConvertWikiLinkToHtmlLink(string input, SPList list)
	{
		return SPWikiUtility.ConvertWikiLinkToHtmlLink(input, list, null, compatibility: false);
	}

	/// <param name="context"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static string GetNewIdPrefix(HttpContext context)
	{
		if (context == null || context.Items == null)
		{
			throw new ArgumentNullException();
		}
		object obj = context.Items["SPShortClientId"];
		int num = ((obj == null) ? 1 : ((int)obj + 1));
		context.Items["SPShortClientId"] = num;
		return "zz" + num.ToString(CultureInfo.InvariantCulture);
	}

	/// <param name="prefix"></param>
	/// <param name="c"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static string GetShortId(string prefix, Control c)
	{
		string text = null;
		while (c != null)
		{
			if (!string.IsNullOrEmpty(c.ID))
			{
				text = c.ID;
				break;
			}
			c = c.Parent;
		}
		if (text != null)
		{
			return prefix + "_" + text;
		}
		return prefix;
	}

	internal static void CheckForNull(object param, string paramName)
	{
		if (param == null)
		{
			throw GetStandardArgumentNullException(paramName);
		}
	}

	internal static Exception GetStandardArgumentNullException(string parameter)
	{
		return new ArgumentNullException(parameter, SPResource.GetString(CultureInfo.CurrentUICulture, "ArgumentNullText", parameter));
	}

	internal static Exception GetStandardArgumentException(string parameter)
	{
		return new ArgumentException(parameter, SPResource.GetString(CultureInfo.CurrentUICulture, "InvalidArgumentText", parameter));
	}

	internal static Exception GetDatabaseNeedsUpgradeException(SPDatabase db)
	{
		ULS.SendTraceTag(3552151u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Database '{0}' with Id '{1}' needs to be upgraded to support this operation.", db.Name, db.Id.ToString());
		return new NotSupportedException(SPResource.GetString("DatabaseNeedsUpgrade", db.Name, db.Id.ToString()));
	}

	internal static ArgumentException CreateArgumentExceptionWithInnerSPException(string message)
	{
		return new ArgumentException(message, new SPException(message));
	}

	internal static string EscapeForStringFormat(string str)
	{
		Regex regex = new Regex("({(?![0-9]+})|(?<!{[0-9]+)})");
		return regex.Replace(str, "$1$1");
	}

	internal static string TrimControls(string strIn)
	{
		if (string.IsNullOrEmpty(strIn))
		{
			return strIn;
		}
		StringBuilder stringBuilder = new StringBuilder(strIn.Length);
		for (int i = 0; i < strIn.Length; i++)
		{
			if (!char.IsControl(strIn[i]))
			{
				stringBuilder.Append(strIn[i]);
			}
		}
		return stringBuilder.ToString();
	}

	internal static string GetUniqueControlId(string baseName)
	{
		int num = 0;
		object obj = HttpContext.Current.Items["GetUniqueControlId"];
		if (obj != null)
		{
			num = (int)obj + 1;
		}
		HttpContext.Current.Items["GetUniqueControlId"] = num;
		string text = baseName;
		if (string.IsNullOrEmpty(text))
		{
			text = "GetUniqueControlId";
		}
		return text + num.ToString(CultureInfo.InvariantCulture);
	}

	internal static HtmlTextWriter CreateHtmlTextWriter(HttpContext context, TextWriter textWriter)
	{
		HtmlTextWriter htmlTextWriter = null;
		if (context.Request != null && context.Request.Browser != null)
		{
			htmlTextWriter = context.Request.Browser.CreateHtmlTextWriter(textWriter);
		}
		if (htmlTextWriter == null)
		{
			htmlTextWriter = new Html32TextWriter(textWriter);
		}
		return htmlTextWriter;
	}

	internal static string StripUrlFileExtension(string url)
	{
		int num = url.LastIndexOf('.');
		if (num >= 0)
		{
			return url.Substring(0, num);
		}
		return url;
	}

	internal static string BasePermissionsToJson(SPBasePermissions perm)
	{
		return "{High:" + ((ulong)perm >> 32).ToString(CultureInfo.InvariantCulture) + ",Low:" + ((ulong)(perm & (SPBasePermissions)4294967295uL)).ToString(CultureInfo.InvariantCulture) + "}";
	}

	internal static string BasePermissionsToJson(SPBasePermissions perm, params Tuple<string, SPBasePermissions>[] permsToEnumerate)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("{");
		for (int i = 0; i < permsToEnumerate.Length; i++)
		{
			Tuple<string, SPBasePermissions> tuple = permsToEnumerate[i];
			stringBuilder.Append("\"");
			stringBuilder.Append(tuple.Item1);
			stringBuilder.Append("\"");
			stringBuilder.Append(": ");
			stringBuilder.Append(perm.HasFlag(tuple.Item2) ? "true" : "false");
			if (i != permsToEnumerate.Length - 1)
			{
				stringBuilder.Append(", ");
			}
		}
		stringBuilder.Append("}");
		return stringBuilder.ToString();
	}

	[FileIOPermission(SecurityAction.Assert, Unrestricted = true)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	internal static Assembly LoadAssembly(string assemblyName)
	{
		Assembly assembly = null;
		SecurityContext.RunAsProcess(delegate
		{
			assembly = Assembly.Load(assemblyName);
		});
		return assembly;
	}

	internal static void ThrowArgumentExceptionWithTraceTag(uint tagId, ULSCat traceCategory, string argumentName, Type argumentExceptionType)
	{
		ThrowArgumentExceptionWithTraceTag(tagId, traceCategory, argumentName, null, null, argumentExceptionType);
	}

	internal static void ThrowArgumentExceptionWithTraceTag(uint tagId, ULSCat traceCategory, string argumentName, Type argumentExceptionType, string resourceId, params object[] resourceArgs)
	{
		string text = null;
		if (!string.IsNullOrEmpty(resourceId) && resourceArgs != null)
		{
			text = SPResource.GetString(resourceId, resourceArgs);
			if (string.IsNullOrEmpty(text))
			{
				throw new ArgumentException("resourceId");
			}
		}
		else if (!string.IsNullOrEmpty(resourceId))
		{
			text = SPResource.GetString(resourceId);
			if (string.IsNullOrEmpty(text))
			{
				throw new ArgumentException("resourceId");
			}
		}
		ThrowArgumentExceptionWithTraceTag(tagId, traceCategory, argumentName, text, text, argumentExceptionType);
	}

	internal static void ThrowArgumentExceptionWithTraceTag(uint tagId, ULSCat traceCategory, string argumentName, string argumentLocalizedMessage, string traceMessage, Type argumentExceptionType)
	{
		string text = null;
		if (null == argumentExceptionType)
		{
			throw new ArgumentNullException("argumentExceptionType");
		}
		text = (string.IsNullOrEmpty(traceMessage) ? (string.IsNullOrEmpty(argumentName) ? string.Format(CultureInfo.InvariantCulture, "Invalid argument. Stack: {0}", new object[1] { new StackTrace().ToString() }) : string.Format(CultureInfo.InvariantCulture, "Invalid argument: {0}. Stack: {1}", new object[2]
		{
			argumentName,
			new StackTrace().ToString()
		})) : (string.IsNullOrEmpty(argumentName) ? string.Format(CultureInfo.InvariantCulture, "Invalid argument. {0}. Stack: {1}", new object[2]
		{
			traceMessage,
			new StackTrace().ToString()
		}) : string.Format(CultureInfo.InvariantCulture, "Invalid argument: {0}. {1}. Stack: {2}", new object[3]
		{
			argumentName,
			traceMessage,
			new StackTrace().ToString()
		})));
		ULS.SendTraceTag(tagId, traceCategory, ULSTraceLevel.Monitorable, text);
		if (argumentExceptionType.Equals(typeof(ArgumentException)))
		{
			if (!string.IsNullOrEmpty(argumentLocalizedMessage))
			{
				if (!string.IsNullOrEmpty(argumentName))
				{
					throw new ArgumentException(argumentLocalizedMessage, argumentName);
				}
				throw new ArgumentException(argumentLocalizedMessage);
			}
			if (!string.IsNullOrEmpty(argumentName))
			{
				throw new ArgumentException(argumentName);
			}
			throw new ArgumentException();
		}
		if (argumentExceptionType.Equals(typeof(ArgumentNullException)))
		{
			if (!string.IsNullOrEmpty(argumentLocalizedMessage))
			{
				if (!string.IsNullOrEmpty(argumentName))
				{
					throw new ArgumentNullException(argumentName, argumentLocalizedMessage);
				}
				Exception innerException = null;
				throw new ArgumentNullException(argumentLocalizedMessage, innerException);
			}
			if (!string.IsNullOrEmpty(argumentName))
			{
				throw new ArgumentNullException(argumentName);
			}
			throw new ArgumentNullException();
		}
		if (argumentExceptionType.Equals(typeof(ArgumentOutOfRangeException)))
		{
			if (!string.IsNullOrEmpty(argumentLocalizedMessage))
			{
				if (!string.IsNullOrEmpty(argumentName))
				{
					throw new ArgumentOutOfRangeException(argumentName, argumentLocalizedMessage);
				}
				Exception innerException2 = null;
				throw new ArgumentOutOfRangeException(argumentLocalizedMessage, innerException2);
			}
			if (!string.IsNullOrEmpty(argumentName))
			{
				throw new ArgumentOutOfRangeException(argumentName);
			}
			throw new ArgumentOutOfRangeException();
		}
		throw new ArgumentException("argumentExceptionType");
	}

	internal static void ThrowSPExceptionWithTraceTag(uint tagId, ULSCat traceCategory, string resourceId, params object[] resourceArgs)
	{
		string text = null;
		string text2 = null;
		if (string.IsNullOrEmpty(resourceId))
		{
			throw new ArgumentNullException("resourceId");
		}
		text2 = ((resourceArgs == null) ? SPResource.GetString(resourceId) : SPResource.GetString(resourceId, resourceArgs));
		text = string.Format(CultureInfo.InvariantCulture, "SPException thrown: Message: {0}. Stack: {1}", new object[2]
		{
			text2,
			new StackTrace().ToString()
		});
		ULS.SendTraceTag(tagId, traceCategory, ULSTraceLevel.Monitorable, text);
		throw new SPException(text2);
	}

	internal static void TraceMessageFromResourceWithTraceTag(uint tagId, ULSCat traceCategory, ULSTraceLevel level, string resourceId, params object[] resourceArgs)
	{
		string text = null;
		if (string.IsNullOrEmpty(resourceId))
		{
			throw new ArgumentNullException("resourceId");
		}
		text = ((resourceArgs == null) ? SPResource.GetString(resourceId) : SPResource.GetString(resourceId, resourceArgs));
		ULS.SendTraceTag(tagId, traceCategory, level, text);
	}

	internal static Guid GetCurrentThreadLockerId()
	{
		return SPThreadContext.GetWithoutCreating<SPTranLockerData>()?.LockerId ?? Guid.Empty;
	}

	[SubsetCallableIncludeInternalMember]
	internal static void SetCurrentThreadLockerId(Guid currentLockerId)
	{
		SPTranLockerData sPTranLockerData = new SPTranLockerData();
		sPTranLockerData.LockerId = currentLockerId;
		SPThreadContext.Set(sPTranLockerData);
	}

	public static bool IsBuiltInFieldDisallowingUniqueness(Guid fieldId)
	{
		if (fieldId == SPBuiltInFieldId.Author || fieldId == SPBuiltInFieldId.Editor || fieldId == SPBuiltInFieldId.Modified || fieldId == SPBuiltInFieldId._UIVersion || fieldId == SPBuiltInFieldId.Created || fieldId == SPBuiltInFieldId._HasCopyDestinations || fieldId == SPBuiltInFieldId.CheckoutUser || fieldId == SPBuiltInFieldId.ContentType)
		{
			return true;
		}
		return false;
	}

	internal static bool IsBlogSitePage(Page curPage)
	{
		if (curPage == null)
		{
			return false;
		}
		SPContext current = SPContext.Current;
		if (current.Web != null && current.Web.WebTemplateId == 9)
		{
			string filePath = curPage.Request.FilePath;
			if (!string.IsNullOrEmpty(filePath))
			{
				string[] array = blogPages;
				foreach (string value in array)
				{
					if (filePath.EndsWith(value, StringComparison.OrdinalIgnoreCase))
					{
						return true;
					}
				}
			}
		}
		return false;
	}

	internal static bool IsBlogFreeFormListViews(SPList list, SPView view)
	{
		if (list == null || view == null)
		{
			return false;
		}
		if (SPViewCollection.StringToSPViewType(view.Type) != SPViewCollection.SPViewType.Html)
		{
			return false;
		}
		SPWeb parentWeb = list.ParentWeb;
		if (parentWeb == null || (parentWeb.WebTemplateId != 9 && parentWeb.Features.GetFeature(BlogFeatureId) != null))
		{
			return false;
		}
		if (list.BaseTemplate == SPListTemplateType.Posts && (view.BaseViewID == "0" || view.BaseViewID == "7" || view.BaseViewID == "8" || view.BaseViewID == "9"))
		{
			return true;
		}
		if (list.BaseTemplate == SPListTemplateType.Categories && view.BaseViewID == "0")
		{
			return true;
		}
		if (list.BaseTemplate == SPListTemplateType.Comments && view.BaseViewID == "0")
		{
			return true;
		}
		if (list.BaseTemplate == SPListTemplateType.Links && view.BaseViewID == "4")
		{
			return true;
		}
		return false;
	}

	internal static Version CanonicalizeVersion(string versionString)
	{
		if (string.IsNullOrEmpty(versionString))
		{
			return new Version("0.0.0.0");
		}
		Version version = new Version(versionString);
		return CanonicalizeVersion(version);
	}

	internal static Version CanonicalizeVersion(Version version)
	{
		if (null == version)
		{
			return new Version("0.0.0.0");
		}
		if (version.Build < 0 || version.Revision < 0)
		{
			version = new Version(version.Major, version.Minor, (version.Build >= 0) ? version.Build : 0, (version.Revision >= 0) ? version.Revision : 0);
		}
		return version;
	}

	public static SPList GetSPListFromName(SPWeb web, Guid webId, string listGuid, string listUrl, string listDisplayName)
	{
		return GetSPListFromName(null, web, webId, listGuid, listUrl, listDisplayName);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public static SPList GetSPListFromName(SPContext context, SPWeb web, Guid webId, string listGuid, string listUrl, string listDisplayName)
	{
		SPList sPList = null;
		if (context != null && context.List != null && (context.List.ID.ToString("B").Equals(listGuid) || context.List.RootFolderUrl.Equals(listUrl) || context.List.Title.Equals(listDisplayName)))
		{
			sPList = context.List;
		}
		if (sPList == null)
		{
			if (!string.IsNullOrEmpty(listGuid))
			{
				sPList = web.Lists.ItemByInternalName(webId, listGuid);
			}
			else if (!string.IsNullOrEmpty(listUrl))
			{
				sPList = web.GetList(web.GetServerRelativeUrlFromUrl(listUrl));
			}
			else if (!string.IsNullOrEmpty(listDisplayName))
			{
				sPList = web.Lists[listDisplayName];
			}
			else if (context != null)
			{
				sPList = context.List;
			}
		}
		return sPList;
	}

	[Obsolete("Please use GetSPListFromName instead", false)]
	public static Guid GetListGuid(SPWeb web, string listNameOrId)
	{
		SPList sPList = null;
		try
		{
			Guid guid = new Guid(listNameOrId);
			sPList = GetSPListFromName(web, web.ID, guid.ToString("B").ToUpper(CultureInfo.InvariantCulture), null, null);
		}
		catch (ArgumentNullException)
		{
		}
		catch (FormatException)
		{
		}
		if (sPList == null)
		{
			try
			{
				sPList = GetSPListFromName(web, web.ID, null, null, listNameOrId);
			}
			catch (FormatException)
			{
			}
		}
		return sPList?.ID ?? Guid.Empty;
	}

	internal static Guid GetListIdFromUrl(SPSite site, SPWeb web, string strWebRelativeListUrl)
	{
		Guid result = Guid.Empty;
		if (site != null && web != null)
		{
			string text = web.StoreRelativeUrl;
			if (text.StartsWith("/", StringComparison.OrdinalIgnoreCase))
			{
				text = text.Substring(1);
			}
			if (!string.IsNullOrEmpty(text))
			{
				text += "/";
			}
			text += strWebRelativeListUrl;
			SqlSession sqlSession = site.SqlSession;
			SqlParameter ListId;
			SqlParameter BaseType;
			SqlParameter ExcludedType;
			SqlParameter ListFlags;
			SqlParameter bNeedNoThrottle;
			SqlParameter ItemCount;
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetContainingListCore(site.ID, web.ID, text, false, out ListId, out BaseType, out ExcludedType, out ListFlags, out bNeedNoThrottle, out ItemCount);
			sqlSession.ExecuteNonQuery(sPSqlCommand);
			if (!((SqlGuid)ListId.SqlValue).IsNull)
			{
				result = (Guid)ListId.Value;
			}
		}
		return result;
	}

	internal static bool PerformListIdFixup(SPSite site, SPWeb web, Dictionary<string, Guid> listIdDict, ref string xmlContents)
	{
		bool result = false;
		if (site == null || web == null)
		{
			return result;
		}
		if (listIdDict == null)
		{
			listIdDict = new Dictionary<string, Guid>();
		}
		string text = "$ListId:";
		string value = ";";
		int num = xmlContents.IndexOf(text, 0, StringComparison.OrdinalIgnoreCase);
		while (num >= 0)
		{
			int num2 = xmlContents.IndexOf(value, num, StringComparison.OrdinalIgnoreCase);
			if (num2 == -1)
			{
				return result;
			}
			int num3 = num + text.Length;
			int length = num2 - num3;
			string text2 = SPHttpUtility.HtmlDecode(xmlContents.Substring(num3, length));
			listIdDict.TryGetValue(text2, out var value2);
			if (value2.Equals(Guid.Empty))
			{
				value2 = GetListIdFromUrl(site, web, text2);
			}
			if (value2.Equals(Guid.Empty))
			{
				web.Request.AddToGuidMap(text2, out var pbstrGuid);
				if (Guid.TryParse(pbstrGuid, out var result2))
				{
					value2 = result2;
				}
			}
			if (!value2.Equals(Guid.Empty) && !listIdDict.ContainsKey(text2))
			{
				listIdDict.Add(text2, value2);
			}
			string text3 = xmlContents.Substring(0, num) + value2.ToString("D") + xmlContents.Substring(num2 + 1, xmlContents.Length - num2 - 1);
			xmlContents = text3;
			num = xmlContents.IndexOf(text, num, StringComparison.OrdinalIgnoreCase);
			result = true;
		}
		return result;
	}

	internal static bool PerformListIdFixup(SPSite site, SPWeb web, ref string xmlContents)
	{
		return PerformListIdFixup(site, web, null, ref xmlContents);
	}

	internal static bool IsFormPageType(PAGETYPE pagetype)
	{
		switch (pagetype)
		{
		case PAGETYPE.PAGE_DISPLAYFORM:
		case PAGETYPE.PAGE_EDITFORM:
		case PAGETYPE.PAGE_NEWFORM:
			return true;
		default:
			return false;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool FlushIISToken()
	{
		if (Environment.OSVersion.Version.Major < 6)
		{
			return false;
		}
		Type typeFromProgID = Type.GetTypeFromProgID("Microsoft.ApplicationHost.AdminManager");
		if (typeFromProgID == null)
		{
			ULS.SendTraceTag(1647392564u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Fail to flush the IIS token. Cannot load type Microsoft.ApplicationHost.AdminManager");
			return false;
		}
		try
		{
			object obj = Activator.CreateInstance(typeFromProgID);
			object obj2 = obj.GetType().InvokeMember("GetAdminSection", BindingFlags.InvokeMethod, null, obj, new object[2] { "system.applicationHost/applicationPools", "MACHINE/WEBROOT/APPHOST" }, CultureInfo.InvariantCulture);
			object obj3 = obj2.GetType().InvokeMember("ChildElements", BindingFlags.GetProperty, null, obj2, new object[0], CultureInfo.InvariantCulture);
			object obj4 = obj3.GetType().InvokeMember("Item", BindingFlags.GetProperty, null, obj3, new object[1] { "applicationPoolsControl" }, CultureInfo.InvariantCulture);
			object obj5 = obj4.GetType().InvokeMember("Methods", BindingFlags.GetProperty, null, obj4, new object[0], CultureInfo.InvariantCulture);
			object obj6 = obj5.GetType().InvokeMember("Item", BindingFlags.GetProperty, null, obj5, new object[1] { "FlushTokenCache" }, CultureInfo.InvariantCulture);
			object obj7 = obj6.GetType().InvokeMember("CreateInstance", BindingFlags.InvokeMethod, null, obj6, new object[0], CultureInfo.InvariantCulture);
			obj7.GetType().InvokeMember("Execute", BindingFlags.InvokeMethod, null, obj7, new object[0], CultureInfo.InvariantCulture);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1647392565u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Fail to flush the IIS token {0}", ex.Message);
			return false;
		}
		return true;
	}

	[Obsolete("Reserved for internal use only.")]
	[SubsetCallableIncludeObsoleteMember]
	public static SqlDbType ParseSqlType(string type)
	{
		SPSqlSchema.SchemaLatest.StringToSqlDbType(type, out var _, out var dbType, out var _);
		return dbType;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.DebugOnly)]
	internal static Stream CreateCoordinatedStreamBuffer(long size)
	{
		SPCoordinatedStreamBuffer sPCoordinatedStreamBuffer = SPCoordinatedStreamBufferFactory.CreateEmptyRaw(size);
		sPCoordinatedStreamBuffer.SetFullFileFilled();
		return sPCoordinatedStreamBuffer.GetStream();
	}

	internal static int LowerBound<TBase, TKey>(TKey key, IList<TBase> sortedList, Func<TBase, TKey> keySelector, IComparer<TKey> keyComparer)
	{
		return LowerBound(key, sortedList, (TKey ky, TBase listItem) => keyComparer.Compare(ky, keySelector(listItem)));
	}

	internal static int LowerBound<TBase, TKey>(TKey key, IList<TBase> sortedList, Func<TBase, TKey> keySelector)
	{
		return LowerBound(key, sortedList, keySelector, Comparer<TKey>.Default);
	}

	internal static int LowerBound<TBase, TKey>(TKey key, IList<TBase> sortedList, Func<TKey, TBase, int> compare)
	{
		if (sortedList != null && compare != null)
		{
			int num = -1;
			int num2 = sortedList.Count;
			while (num2 - num > 1)
			{
				int num3 = num + num2 >> 1;
				if (compare(key, sortedList[num3]) > 0)
				{
					num = num3;
				}
				else
				{
					num2 = num3;
				}
			}
			return num2;
		}
		return 0;
	}

	internal static IDictionary<KeyType, ValType> MergeDictionaries<KeyType, ValType>(IDictionary<KeyType, ValType> toGrow, IDictionary<KeyType, ValType> toAppend)
	{
		if (toAppend == null)
		{
			throw new ArgumentNullException("toAppend");
		}
		if (toGrow == null)
		{
			throw new ArgumentNullException("toGrow");
		}
		foreach (KeyType key in toAppend.Keys)
		{
			toGrow[key] = toAppend[key];
		}
		return toGrow;
	}

	internal static string EnumerableToString<T>(IEnumerable<T> enumerable, string separator)
	{
		if (enumerable == null)
		{
			return string.Empty;
		}
		if (separator == null)
		{
			throw new ArgumentNullException("separator");
		}
		StringBuilder stringBuilder = new StringBuilder();
		foreach (T item in enumerable)
		{
			if (item != null)
			{
				string value = item.ToString();
				if (!string.IsNullOrEmpty(value))
				{
					stringBuilder.Append(value);
					stringBuilder.Append(separator);
				}
			}
		}
		if (stringBuilder.Length != 0)
		{
			return stringBuilder.Remove(stringBuilder.Length - separator.Length, separator.Length).ToString();
		}
		return string.Empty;
	}

	/// <typeparam name="T"></typeparam>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.GenericMethod)]
	public static int BinarySearchWithFallback<T>(IList<T> lst, T t, IComparer comparer, out bool found)
	{
		if (lst == null)
		{
			throw new ArgumentNullException("lst");
		}
		if (comparer == null)
		{
			throw new ArgumentNullException("comparer");
		}
		int num = 0;
		int num2 = lst.Count;
		while (num2 > num)
		{
			int num3 = (num2 - num) / 2 + num;
			int num4 = comparer.Compare(t, lst[num3]);
			if (num4 == 0)
			{
				found = true;
				return num3;
			}
			if (num4 < 0)
			{
				num2 = num3;
			}
			else
			{
				num = num3 + 1;
			}
		}
		found = num < lst.Count && comparer.Compare(t, lst[num]) == 0;
		return num;
	}

	internal static string GetApplicationPoolName()
	{
		string retVal = string.Empty;
		if (SPSecurity.CurrentProcessIsWebServer())
		{
			SecurityContext.RunAsProcess(delegate
			{
				using Process process = Process.GetCurrentProcess();
				retVal = process.StartInfo.EnvironmentVariables["app_pool_id"];
				if (string.IsNullOrEmpty(retVal))
				{
					ULS.SendTraceTag(1647392566u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "cannot get app_pool_id");
				}
			});
		}
		return retVal;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public static SecureString GetV3SecurePassword(SPProcessIdentity pi)
	{
		return pi.V3SecurePassword();
	}

	internal static void BuildExtendedRelatedFieldsData(SPWeb web, List<SPRelatedFieldExtendedData> extendedDataList, SPRelatedFieldCollection relatedFields, bool bNeverAppendFieldTitle)
	{
		Dictionary<Guid, List<SPRelatedField>> dictionary = new Dictionary<Guid, List<SPRelatedField>>();
		foreach (SPRelatedField relatedField2 in relatedFields)
		{
			List<SPRelatedField> list = null;
			if (dictionary.ContainsKey(relatedField2.ListId))
			{
				list = dictionary[relatedField2.ListId];
			}
			else
			{
				list = new List<SPRelatedField>();
				dictionary.Add(relatedField2.ListId, list);
			}
			list.Add(relatedField2);
		}
		foreach (List<SPRelatedField> value in dictionary.Values)
		{
			if (value.Count == 1)
			{
				SPRelatedField relatedField = value[0];
				SPRelatedFieldExtendedData relatedFieldData = SPRelatedFieldExtendedData.GetRelatedFieldData(web.Site, web, relatedField, includeFieldInformation: false);
				if (relatedFieldData != null)
				{
					extendedDataList.Add(relatedFieldData);
				}
				continue;
			}
			foreach (SPRelatedField item in value)
			{
				SPRelatedFieldExtendedData relatedFieldData2 = SPRelatedFieldExtendedData.GetRelatedFieldData(web.Site, web, item, !bNeverAppendFieldTitle);
				if (relatedFieldData2 != null)
				{
					extendedDataList.Add(relatedFieldData2);
				}
			}
		}
	}

	internal static string GetCascadeDeleteWarningMessage(SPRelatedFieldCollection cascadeDeleteRelatedFields, SPWeb web)
	{
		StringBuilder stringBuilder = new StringBuilder();
		List<SPRelatedFieldExtendedData> list = new List<SPRelatedFieldExtendedData>();
		BuildExtendedRelatedFieldsData(web, list, cascadeDeleteRelatedFields, bNeverAppendFieldTitle: true);
		if (list.Count > 0)
		{
			Guid listId = list[0].ListId;
			stringBuilder.Append(list[0].ResolvedListTitle);
			for (int i = 1; i < list.Count; i++)
			{
				if (list[i].ListId != listId)
				{
					listId = list[i].ListId;
					stringBuilder.Append(", ");
					stringBuilder.Append(list[i].ResolvedListTitle);
				}
			}
			if (web.Site.WebApplication.RecycleBinEnabled)
			{
				return SPResource.GetString("CascadeRecycleWarningMessage", stringBuilder.ToString());
			}
			return SPResource.GetString("CascadeDeleteWarningMessage", stringBuilder.ToString());
		}
		if (web.Site.WebApplication.RecycleBinEnabled)
		{
			return SPResource.GetString("CascadeRecycleWarningMessageGeneric");
		}
		return SPResource.GetString("CascadeDeleteWarningMessageGeneric");
	}

	public static string ConcatUrls(string firstPart, string secondPart)
	{
		return SPUrlUtility.CombineUrl(firstPart, secondPart);
	}

	internal static string CustomXslsForFolder(string folder, string matchingFiles, string excludeFile, string customXsls)
	{
		DirectoryInfo directoryInfo = new DirectoryInfo(folder);
		FileInfo[] files = directoryInfo.GetFiles(matchingFiles);
		FileInfo[] array = files;
		foreach (FileInfo fileInfo in array)
		{
			if (!string.Equals(fileInfo.Name, excludeFile, StringComparison.OrdinalIgnoreCase))
			{
				customXsls = ((!string.IsNullOrEmpty(customXsls)) ? (customXsls + ";" + fileInfo.Name) : fileInfo.Name);
			}
		}
		return customXsls;
	}

	internal static string CustomXsls()
	{
		string folder = GetLayoutsSetupPath() + Path.DirectorySeparatorChar + "xsl" + Path.DirectorySeparatorChar;
		string empty = string.Empty;
		empty = CustomXslsForFolder(folder, "fldtypes*.xsl", "fldtypes.xsl", empty);
		return CustomXslsForFolder(folder, "vwstyles*.xsl", "vwstyles.xsl", empty);
	}

	internal static bool IsValidCompatibilityLevel(int compatibilityLevel)
	{
		if (15 != compatibilityLevel)
		{
			return 14 == compatibilityLevel;
		}
		return true;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static int GetDefaultCompatibilityLevel(SPWebApplication webApp, SPSiteSubscription siteSubscription)
	{
		if (siteSubscription != null)
		{
			return SPTenantAdmin.GetEffectiveCompatibilityRange(webApp, siteSubscription).DefaultCompatibilityLevel;
		}
		if (null == webApp)
		{
			return 15;
		}
		return webApp.CompatibilityRange.DefaultCompatibilityLevel;
	}

	internal static X509Certificate2 FindCertificateByThumbprint(StoreName storeName, string certificateThumbprint)
	{
		if (string.IsNullOrEmpty(certificateThumbprint))
		{
			throw new ArgumentNullException("certificateThumbprint");
		}
		X509Store x509Store = null;
		X509Certificate2 result = null;
		try
		{
			x509Store = new X509Store(storeName, StoreLocation.LocalMachine);
			x509Store.Open(OpenFlags.ReadOnly);
			X509Certificate2Collection x509Certificate2Collection = x509Store.Certificates.Find(X509FindType.FindByThumbprint, certificateThumbprint, validOnly: false);
			if (x509Certificate2Collection != null && x509Certificate2Collection.Count == 1)
			{
				result = new X509Certificate2(x509Certificate2Collection[0]);
			}
		}
		catch (CryptographicException)
		{
		}
		finally
		{
			x509Store?.Close();
		}
		return result;
	}

	internal static bool IsSaveConflictHresult(int hr)
	{
		if (hr != -2130575339 && hr != -2130575305)
		{
			return hr == -2147023746;
		}
		return true;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool IsSaveConflictException(Exception ex)
	{
		int hrErr;
		return IsSaveConflictException(ex, out hrErr);
	}

	internal static bool IsSaveConflictException(Exception ex, out int hrErr)
	{
		if (ex == null)
		{
			throw new ArgumentNullException("ex");
		}
		bool flag = false;
		int hrErr2 = 0;
		hrErr = 0;
		if (ex is SPException)
		{
			hrErr2 = (ex as SPException).ErrorCode;
		}
		else if (ex is COMException)
		{
			hrErr2 = (ex as ExternalException).ErrorCode;
		}
		flag = IsSaveConflictHresult(hrErr2);
		if (!flag && ex.InnerException != null)
		{
			flag = IsSaveConflictException(ex.InnerException, out hrErr2);
		}
		if (flag)
		{
			hrErr = hrErr2;
		}
		return flag;
	}

	internal static bool ExcludedFromPartialRendering(Page page, Control control)
	{
		if (page == null)
		{
			throw new ArgumentNullException("page");
		}
		if (control == null)
		{
			throw new ArgumentNullException("control");
		}
		ScriptManager current = ScriptManager.GetCurrent(page);
		if (current != null && current.IsInAsyncPostBack)
		{
			UpdatePanel containerUpdatePanel = GetContainerUpdatePanel(page, control);
			if (containerUpdatePanel == null)
			{
				return false;
			}
			return !containerUpdatePanel.IsInPartialRendering;
		}
		return false;
	}

	private static UpdatePanel GetContainerUpdatePanel(Page page, Control control)
	{
		if (control == null || page == null)
		{
			return null;
		}
		Control control2 = control;
		while (control2 != null && control2 != page.Form)
		{
			if (control2 is UpdatePanel result)
			{
				return result;
			}
			control2 = control2.Parent;
		}
		return null;
	}

	internal static string RemoveXmlAttributeWithNameAndValueFromFirstNode(string sourceXml, string nodeName, string attributeNameAndValue)
	{
		int num = -1;
		int indexStartOfNode = -1;
		int indexEndOfNode = -1;
		GetIndexBoundsOfFirstXmlNode(sourceXml, nodeName, out indexStartOfNode, out indexEndOfNode);
		if (-1 == indexStartOfNode || -1 == indexEndOfNode)
		{
			return sourceXml;
		}
		string text = string.Format(CultureInfo.InvariantCulture, " {0}", new object[1] { attributeNameAndValue });
		num = sourceXml.IndexOf(text, 0, indexEndOfNode + 1, StringComparison.Ordinal);
		if (-1 != num)
		{
			return sourceXml.Substring(0, num) + sourceXml.Substring(num + text.Length);
		}
		return sourceXml;
	}

	internal static string RemoveXmlAttributeWithNameFromFirstNode(string sourceXml, string nodeName, string attributeName)
	{
		int num = -1;
		int indexStartOfNode = -1;
		int indexEndOfNode = -1;
		GetIndexBoundsOfFirstXmlNode(sourceXml, nodeName, out indexStartOfNode, out indexEndOfNode);
		if (-1 == indexStartOfNode || -1 == indexEndOfNode)
		{
			return sourceXml;
		}
		string value = string.Format(CultureInfo.InvariantCulture, " {0}=", new object[1] { attributeName });
		num = sourceXml.IndexOf(value, 0, indexEndOfNode + 1, StringComparison.Ordinal);
		if (-1 != num)
		{
			int num2 = -1;
			int num3 = sourceXml.IndexOf("\"", num, indexEndOfNode + 1 - num, StringComparison.Ordinal);
			if (-1 != num3)
			{
				num2 = sourceXml.IndexOf("\"", num3 + 1, indexEndOfNode + 1 - (num3 + 1), StringComparison.Ordinal);
				if (-1 != num2)
				{
					return sourceXml.Substring(0, num) + sourceXml.Substring(num2 + 1);
				}
			}
		}
		return sourceXml;
	}

	internal static string AddXmlAttributeToFirstNode(string sourceXml, string nodeName, string attributeNameValue)
	{
		int indexStartOfNode = -1;
		int indexEndOfNode = -1;
		GetIndexBoundsOfFirstXmlNode(sourceXml, nodeName, out indexStartOfNode, out indexEndOfNode);
		if (-1 == indexStartOfNode || -1 == indexEndOfNode)
		{
			return sourceXml;
		}
		string text = string.Format(CultureInfo.InvariantCulture, " {0}", new object[1] { attributeNameValue });
		return sourceXml.Substring(0, indexEndOfNode) + text + sourceXml.Substring(indexEndOfNode);
	}

	private static void GetIndexBoundsOfFirstXmlNode(string sourceXml, string nodeName, out int indexStartOfNode, out int indexEndOfNode)
	{
		int num = -1;
		int num2 = 1;
		indexStartOfNode = -1;
		indexEndOfNode = -1;
		string value = string.Format(CultureInfo.InvariantCulture, "<{0} ", new object[1] { nodeName });
		num2 = sourceXml.IndexOf(value, 0, sourceXml.Length, StringComparison.Ordinal);
		if (-1 != num2)
		{
			int num3 = sourceXml.IndexOf(">", num2, sourceXml.Length - num2, StringComparison.Ordinal);
			int num4 = sourceXml.IndexOf("/>", num2, sourceXml.Length - num2, StringComparison.Ordinal);
			if (-1 != num3 || -1 != num4)
			{
				num = ((-1 == num4) ? num3 : ((-1 == num3) ? num4 : ((num4 >= num3) ? num3 : num4)));
				indexStartOfNode = num2;
				indexEndOfNode = num;
			}
		}
	}

	internal static bool IsReservedListName(string listName)
	{
		if (string.IsNullOrEmpty(listName))
		{
			return false;
		}
		string[] globalListNames = GlobalListNames;
		foreach (string strA in globalListNames)
		{
			if (string.Compare(strA, listName, StringComparison.OrdinalIgnoreCase) == 0)
			{
				return true;
			}
		}
		return false;
	}

	internal static bool IsGlobalList(string listName)
	{
		return s_globalList.Contains(listName);
	}

	internal static bool IsGroupWeb(SPWeb web)
	{
		if (web != null)
		{
			return null != web.Features[Guid.Parse("25C934E9-FAF5-49FD-9BB5-4EEB1571EF64")];
		}
		return false;
	}

	internal static void ConfigServiceHostIfClaimsAuth(ServiceHost serviceHost)
	{
		if (serviceHost == null)
		{
			throw new ArgumentNullException("serviceHost");
		}
		if (HttpContext.Current != null && HttpContext.Current.Request != null)
		{
			Uri contextUri = SPAlternateUrl.ContextUri;
			string text = ((contextUri == null) ? string.Empty : contextUri.OriginalString);
			ULS.SendTraceTag(2151951u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "The context uri in ConfigServiceHostIfClaimsAuth is {0}", text);
			SPWebApplication webApplication;
			SPUrlZone zone;
			SPIisSettings settingsForContext = SPClaimProviderManager.GetSettingsForContext(contextUri, fallbackToHttpContext: false, out webApplication, out zone);
			if (!(webApplication != null) || settingsForContext == null)
			{
				ULS.SendTraceTag(2126230u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Either the web application or the SPIisSettings Object for url '{0}' could not be found when configuring the service host.", text);
				throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "WebApplicationLookupFailed", text));
			}
			if (settingsForContext.ClaimsAuthenticationEnabled)
			{
				Microsoft.IdentityModel.Configuration.ServiceConfiguration serviceConfiguration = new Microsoft.IdentityModel.Configuration.ServiceConfiguration();
				serviceConfiguration.SaveBootstrapTokens = true;
				SPSaml11BaseTokenHandler sPSaml11BaseTokenHandler = new SPSaml11BaseTokenHandler();
				serviceConfiguration.SecurityTokenHandlers.AddOrReplace(sPSaml11BaseTokenHandler);
				serviceConfiguration.CertificateValidator = SPCertificateValidator.Default;
				serviceConfiguration.CertificateValidationMode = X509CertificateValidationMode.Custom;
				FederatedServiceCredentials.ConfigureServiceHost(serviceHost, serviceConfiguration);
				serviceHost.Authorization.ServiceAuthorizationManager = new CustomServiceAuthorizationManager();
			}
		}
	}

	internal static bool IsClaimsWindowsUser()
	{
		if (Thread.CurrentPrincipal.Identity is IClaimsIdentity { IsAuthenticated: not false } claimsIdentity)
		{
			Microsoft.IdentityModel.Claims.Claim singleClaim = claimsIdentity.Claims.GetSingleClaim(SPClaimTypes.IdentityProvider);
			return SPClaim.EqualClaimValues(singleClaim.Value, SPIdentityProviderTypes.Windows);
		}
		return false;
	}

	public static string GetShortGuid(Guid value)
	{
		StringBuilder stringBuilder = new StringBuilder(Convert.ToBase64String(value.ToByteArray()));
		stringBuilder.Replace('+', '-');
		stringBuilder.Replace('/', '_');
		return stringBuilder.ToString(0, 22);
	}

	public static Guid GetGuidFromShortGuid(string shortGuid)
	{
		if (string.IsNullOrEmpty(shortGuid))
		{
			return Guid.Empty;
		}
		if (shortGuid.Length != 22)
		{
			ThrowArgumentExceptionWithTraceTag(1578714u, ULSCat.msoulscat_WSS_General, "shortGuid", typeof(ArgumentException));
		}
		StringBuilder stringBuilder = new StringBuilder(shortGuid);
		stringBuilder.Replace('-', '+');
		stringBuilder.Replace('_', '/');
		stringBuilder.Append("==");
		return new Guid(Convert.FromBase64String(stringBuilder.ToString()));
	}

	public static bool TryGetGuidFromShortGuid(string shortGuid, out Guid guid)
	{
		guid = Guid.Empty;
		try
		{
			guid = GetGuidFromShortGuid(shortGuid);
		}
		catch (Exception)
		{
			guid = Guid.Empty;
			return false;
		}
		return true;
	}

	internal static string ValidateDomainName(string domainName, int padding)
	{
		string text = null;
		char[] trimChars = new char[3] { '.', ' ', '-' };
		if (string.IsNullOrEmpty(domainName))
		{
			ThrowSPExceptionWithTraceTag(885859u, ULSCat.msoulscat_WSS_General, "ValidateDomainNameVerbiage");
		}
		text = domainName.Trim(trimChars);
		if (string.IsNullOrEmpty(text))
		{
			ThrowSPExceptionWithTraceTag(885888u, ULSCat.msoulscat_WSS_General, "ValidateDomainNameVerbiage");
		}
		int length = text.Length;
		int num = 255 - padding;
		if (num < length)
		{
			ThrowSPExceptionWithTraceTag(885889u, ULSCat.msoulscat_WSS_General, "ValidateDomainNameVerbiage", num.ToString(CultureInfo.CurrentCulture));
		}
		for (int i = 0; i < length; i++)
		{
			char c = text[i];
			if ('.' != c && '-' != c && !char.IsLetterOrDigit(text[i]))
			{
				ThrowSPExceptionWithTraceTag(885890u, ULSCat.msoulscat_WSS_General, "ContainsIllegalChar", text, text[i]);
			}
		}
		return text;
	}

	internal static bool CanInstallApps()
	{
		AppManagementService local = AppManagementService.Local;
		if (null == local)
		{
			TraceMessageFromResourceWithTraceTag(0u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.High, "AppManagementServiceNotAvailable", null);
			return false;
		}
		if (string.IsNullOrEmpty(local.AppDomain))
		{
			TraceMessageFromResourceWithTraceTag(0u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.High, "AppDomainNotConfigured", null);
			return false;
		}
		SPSiteSubscriptionSettingsManager local2 = SPSiteSubscriptionSettingsManager.Local;
		if (local2 == null)
		{
			TraceMessageFromResourceWithTraceTag(885893u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.High, "SubscriptionSettingsNotConfigured", null);
			return false;
		}
		return true;
	}

	internal static bool CanInstallAppsInSite(SPSite site)
	{
		if (site == null)
		{
			ThrowArgumentExceptionWithTraceTag(885894u, ULSCat.msoulscat_WSS_AppDeployment, "site", typeof(ArgumentNullException));
		}
		if (!CanInstallApps())
		{
			return false;
		}
		if (!IsValidAppInstallationConfiguration(site))
		{
			return false;
		}
		return true;
	}

	internal static bool IsValidAppInstallationConfiguration(SPSite site)
	{
		AppManagementServiceApplicationProxy appManagementServiceApplicationProxy = null;
		SPServiceContext context = SPServiceContext.GetContext(site);
		if (context != null)
		{
			appManagementServiceApplicationProxy = AppManagementServiceApplicationProxy.GetProxy(context);
		}
		if (appManagementServiceApplicationProxy == null || appManagementServiceApplicationProxy.Status != SPObjectStatus.Online)
		{
			TraceMessageFromResourceWithTraceTag(0u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.High, "AppManagementServiceApplicationProxyNotAvailable", site.Url);
			return false;
		}
		SPSiteSubscriptionIdentifier sPSiteSubscriptionIdentifier = null;
		sPSiteSubscriptionIdentifier = ((site.SiteSubscription != null) ? site.SiteSubscription.Id : SPSiteSubscriptionIdentifier.Default);
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(sPSiteSubscriptionIdentifier);
		if (!settings.MetadataExists)
		{
			TraceMessageFromResourceWithTraceTag(885895u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.High, "SPSiteSubscriptionMetadataForSiteNotFound", site.Url);
			return false;
		}
		return true;
	}

	[ClientCallable]
	public static List<SPListItem> LocalizeWebPartGallery(SPListItemCollection items)
	{
		if (items == null || !items.List.IsCatalog_Client || items.List.BaseTemplate != SPListTemplateType.WebPartCatalog)
		{
			throw new ArgumentException();
		}
		List<SPListItem> list = new List<SPListItem>(items.Count);
		foreach (SPListItem item in items)
		{
			item["Title"] = GetLocalizedString((string)item["Title"], null, (uint)Thread.CurrentThread.CurrentUICulture.LCID);
			item["Group"] = GetLocalizedString((string)item["Group"], null, (uint)Thread.CurrentThread.CurrentUICulture.LCID);
			list.Add(item);
		}
		return list;
	}

	internal static void ModifyHtmlTagAttribute(string tagName, string attributeName, string cssStr, Page p)
	{
		if (p == null)
		{
			return;
		}
		p.PreRenderComplete += delegate
		{
			Func<HtmlGenericControl, bool> predicate = (HtmlGenericControl hgc) => hgc.TagName == tagName;
			HtmlGenericControl htmlGenericControl = null;
			MasterPage masterPage = null;
			masterPage = p.Master;
			while (htmlGenericControl == null && masterPage != null)
			{
				try
				{
					htmlGenericControl = masterPage.Controls.OfType<HtmlGenericControl>().Single(predicate);
				}
				catch (Exception)
				{
				}
				masterPage = masterPage.Controls.OfType<MasterPage>().ElementAtOrDefault(0);
			}
			htmlGenericControl?.Attributes.Add(attributeName, string.IsNullOrEmpty(htmlGenericControl.Attributes[attributeName]) ? cssStr : (htmlGenericControl.Attributes[attributeName] + " " + cssStr));
		};
	}

	internal static SPHtmlTag GetSPHtmlTag(Page p)
	{
		SPHtmlTag sPHtmlTag = null;
		if (p != null)
		{
			MasterPage masterPage = p.Master;
			while (sPHtmlTag == null && masterPage != null)
			{
				sPHtmlTag = masterPage.FindControl("SPHtmlTag") as SPHtmlTag;
				masterPage = masterPage.Controls.OfType<MasterPage>().ElementAtOrDefault(0);
			}
		}
		return sPHtmlTag;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static SPAppLicense GetTopEntitlement(SPAppLicenseCollection entitlements)
	{
		if (entitlements == null)
		{
			throw new ArgumentNullException("entitlements");
		}
		SPAppLicense sPAppLicense = null;
		foreach (SPAppLicense entitlement in entitlements)
		{
			if (sPAppLicense == null)
			{
				sPAppLicense = entitlement;
				continue;
			}
			byte b2;
			byte b = (b2 = 0);
			b = (byte)(b | ((!sPAppLicense.IsLicenseExpired) ? 8 : 0));
			b2 = (byte)(b2 | ((!entitlement.IsLicenseExpired) ? 8 : 0));
			b = (byte)(b | ((!sPAppLicense.IsTokenExpired) ? 4 : 0));
			b2 = (byte)(b2 | ((!entitlement.IsTokenExpired) ? 4 : 0));
			b = (byte)(b | ((sPAppLicense.LicenseTypeRank <= entitlement.LicenseTypeRank) ? 2 : 0));
			b2 = (byte)(b2 | ((entitlement.LicenseTypeRank <= sPAppLicense.LicenseTypeRank) ? 2 : 0));
			int num = entitlement.LicenseAcquisitionDate.CompareTo(sPAppLicense.LicenseAcquisitionDate);
			b2 = (byte)((uint)b2 | ((num > 0) ? 1u : 0u));
			b = (byte)((uint)b | ((num < 0) ? 1u : 0u));
			sPAppLicense = ((b2 > b) ? entitlement : sPAppLicense);
		}
		return sPAppLicense;
	}

	[ClientCallableMethod(Name = "GetAppLicenseInformation", OperationType = OperationType.Read)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static SPAppLicenseCollection GetAppLicenseInformation(Guid productId)
	{
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		if (contextWeb == null)
		{
			throw new InvalidOperationException(SPResource.GetString(CultureInfo.CurrentCulture, "SPWebUnavailable"));
		}
		contextWeb.CheckPermissions(SPBasePermissions.ViewPages);
		SPAppLicenseManager sPAppLicenseManager = new SPAppLicenseManager(contextWeb);
		if (SPAppRequestContext.Current == null || SPAppRequestContext.Current.AppIdentifier == null)
		{
			SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException(SPResource.GetString(CultureInfo.CurrentCulture, "SPAppContextUnavailable")));
		}
		return sPAppLicenseManager.CheckLicense(productId, SPAppRequestContext.Current.AppIdentifier);
	}

	[ClientCallableMethod(Name = "ImportAppLicense")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static void ImportAppLicense(string licenseTokenToImport, string contentMarket, string billingMarket, string appName, Uri iconUrl, string providerName, int appSubtype)
	{
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		if (contextWeb == null)
		{
			ULS.SendTraceTag(2132195u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "ImportAppLicense API call is made to an unavailable web.");
			throw new InvalidOperationException(SPResource.GetString(CultureInfo.CurrentCulture, "SPWebUnavailable"));
		}
		if (!contextWeb.UserIsSiteAdmin)
		{
			ULS.SendTraceTag(2134016u, ULSCat.msoulscat_WSS_AppMarketplace, ULSTraceLevel.High, "ImportAppLicense API can only be called by site collection administrators.");
			SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
		}
		SPAppLicenseManager sPAppLicenseManager = new SPAppLicenseManager(contextWeb);
		XElement fullLicenseToken = null;
		SPAppLicense licenseResponse = null;
		RequestStatus entitlementStatus = RequestStatus.Malformed;
		if (!SPAppLicense.IsTestToken(licenseTokenToImport, out fullLicenseToken))
		{
			OfficeProxy.VerifyEntitlement(contentMarket, licenseTokenToImport, out licenseResponse, out entitlementStatus);
			if (entitlementStatus != RequestStatus.OK)
			{
				throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentCulture, "LicenseTokenCannotBeValidatedError"), "licenseTokenToImport");
			}
		}
		else
		{
			Guid deploymentId = sPAppLicenseManager.GetDeploymentId();
			licenseTokenToImport = SPAppLicense.InjectDeploymentId(fullLicenseToken, deploymentId);
		}
		if (licenseResponse == null)
		{
			licenseResponse = SPAppLicense.CreateAppLicenseFromEntitlementToken(licenseTokenToImport, contentMarket, billingMarket, SPAppLicense.ExtractTokenElementFromXML(fullLicenseToken));
		}
		sPAppLicenseManager.ImportLicense(licenseResponse, contentMarket, billingMarket, appName, iconUrl, providerName, appSubtype);
	}

	[ClientCallableMethod(Name = "GetAppLicenseDeploymentId", OperationType = OperationType.Read)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static Guid GetAppLicenseDeploymentId()
	{
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		if (contextWeb == null)
		{
			throw new InvalidOperationException(SPResource.GetString(CultureInfo.CurrentCulture, "SPWebUnavailable"));
		}
		if (!contextWeb.UserIsSiteAdmin)
		{
			SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
		}
		SPAppLicenseManager sPAppLicenseManager = new SPAppLicenseManager(contextWeb);
		return sPAppLicenseManager.GetDeploymentId();
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static string GetMarketplaceServiceUrl()
	{
		return OfficeServiceUrls.BaseUrl;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static string GetMarketplaceAppInfoQueryUrl()
	{
		return OfficeServiceUrls.AppInfoQueryUrl;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool GetOfficeStoreAppsDefaultActivation(SPWeb web)
	{
		return OfficeExtensionSettingsBase.GetOfficeStoreSetting(web).AllowOfficeExtensionsFromMarketplace;
	}

	[ClientCallableExceptionConstraint(FixedId = "argumentException", ErrorType = typeof(ArgumentException), Condition = "Thrown when the 'error' parameter is null or empty.")]
	[ClientCallableExceptionConstraint(FixedId = "unauthorizedAccess", ErrorType = typeof(UnauthorizedAccessException), Condition = "Thrown if the web in context is not an appweb or app identity is not set.")]
	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static LogAppErrorResult LogCustomAppError([ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)][ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string error)
	{
		return SPAppUsageUtility.LogCustomAppError(error);
	}

	[ClientCallableExceptionConstraint(FixedId = "argumentException", ErrorType = typeof(ArgumentException), Condition = "Thrown when the 'error' parameter is null or empty or productId parameter is empty.")]
	[ClientCallableExceptionConstraint(FixedId = "unauthorizedAccess", ErrorType = typeof(UnauthorizedAccessException), Condition = "Thrown if app context is not found.")]
	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static LogAppErrorResult LogCustomRemoteAppError([ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)] Guid productId, [ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)][ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string error)
	{
		return SPAppUsageUtility.LogCustomRemoteAppError(productId, error);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static string GetMasterPageOverride(HttpContext context)
	{
		if (context != null)
		{
			return HttpContext.Current.Request["MasterPageOverride"];
		}
		return null;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal static void WriteStreamToResponse(Stream strm, HttpResponse response, long offset, long cbLength)
	{
		using (new SPMonitoredScope("WriteStreamToHttpResponse", 1000u))
		{
			byte[] array = new byte[65536];
			Stream outputStream = response.OutputStream;
			cbLength.ToString("G", CultureInfo.InvariantCulture);
			response.BufferOutput = false;
			try
			{
				strm.Position = offset;
				int num;
				do
				{
					num = strm.Read(array, 0, array.Length);
					if (num > 0)
					{
						if (!response.IsClientConnected)
						{
							break;
						}
						if (cbLength < num)
						{
							outputStream.Write(array, 0, (int)cbLength);
						}
						else
						{
							outputStream.Write(array, 0, num);
						}
						cbLength -= num;
					}
				}
				while (num >= array.Length && cbLength > 0);
			}
			catch
			{
				response.Clear();
				response.Close();
				throw;
			}
		}
	}

	internal static void CheckFrameworkAndProcess()
	{
		Version version = Environment.Version;
		if (version.Major != 4)
		{
			string text = SPResource.GetString(CultureInfo.CurrentUICulture, "UnsupportedRuntimeVersion", version.ToString());
			ULS.SendTraceTag(1385886u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Monitorable, text);
			throw new PlatformNotSupportedException(text);
		}
		if (!Environment.Is64BitProcess)
		{
			string text2 = SPResource.GetString(CultureInfo.CurrentUICulture, "UnsupportedProcess");
			ULS.SendTraceTag(1385887u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Monitorable, text2);
			throw new PlatformNotSupportedException(text2);
		}
	}

	public static string GetThemedImageUrl(string originalUrl, string themeKey)
	{
		return GetThemedImageUrlCore(originalUrl, themeKey, clientSupportsTheming: true);
	}

	internal static string GetThemedImageUrlForGenericClient(string originalUrl, string themeKey)
	{
		return GetThemedImageUrlCore(originalUrl, themeKey, ThemingUtils.UseClientSideThemingWithoutProcessingFiles);
	}

	private static string GetThemedImageUrlCore(string originalUrl, string themeKey, bool clientSupportsTheming)
	{
		if (!string.IsNullOrEmpty(originalUrl) && !string.IsNullOrEmpty(themeKey))
		{
			if (clientSupportsTheming && ThemingUtils.UseClientSideTheming)
			{
				return GetImageUrlWithRevision(originalUrl) + "#ThemeKey=" + themeKey;
			}
			string themedCssFolderUrl = GetThemedCssFolderUrl();
			if (themedCssFolderUrl != null)
			{
				string themedImageFileName = GetThemedImageFileName(originalUrl, themeKey);
				if (SPContext.Current.Web.ThemedCssFolderUrl == null)
				{
					return GetImageUrlWithRevision(SPUrlUtility.CombineUrl(themedCssFolderUrl, themedImageFileName));
				}
				return SPUrlUtility.CombineUrl(themedCssFolderUrl, themedImageFileName);
			}
		}
		if (SPContext.Current.Web.ThemedCssFolderUrl == null)
		{
			return GetImageUrlWithRevision(originalUrl);
		}
		return originalUrl;
	}

	internal static string GetThemedCssFolderUrl()
	{
		string result = null;
		string themeOverride = null;
		string strShareGenerated = null;
		if (SPContext.Current != null && SPContext.Current.Web != null)
		{
			SPWeb web = SPContext.Current.Web;
			ResolveThemeOverrideAndShareGenerated(out themeOverride, out strShareGenerated);
			if (!string.IsNullOrEmpty(themeOverride))
			{
				bool shareGenerated = string.IsNullOrEmpty(strShareGenerated) || strShareGenerated.Equals("TRUE", StringComparison.OrdinalIgnoreCase);
				result = (themeOverride.Equals("none", StringComparison.OrdinalIgnoreCase) ? null : ((web.Site.CompatibilityLevel < 15) ? ThmxTheme.GetThemedStylesFolderUrl(shareGenerated, web, themeOverride) : themeOverride));
			}
			else
			{
				result = web.ThemedCssFolderUrl;
			}
		}
		return result;
	}

	internal static string GetThemedImageFileName(string originalUrl, string themeKey)
	{
		if (!string.IsNullOrEmpty(originalUrl) && themeKey != null)
		{
			originalUrl = RemoveRevisionFromImageUrl(originalUrl);
			string text = GetUrlFileName(originalUrl);
			if (text.EndsWith(".gif", StringComparison.OrdinalIgnoreCase))
			{
				int num = originalUrl.LastIndexOf(text, StringComparison.OrdinalIgnoreCase);
				originalUrl = originalUrl.Insert(num + text.Length, ".png");
				text += ".png";
			}
			text = ThemingUtils.MaybeUpdateFileNameForThemedExtension(text);
			string text2 = originalUrl.ToUpperInvariant().Replace("THEMABLE/", string.Empty) + themeKey;
			uint hashCode = (uint)text2.GetHashCode();
			int num2 = text.LastIndexOf('.');
			if (-1 == num2)
			{
				return originalUrl;
			}
			SPWeb sPWeb = ((SPContext.Current == null) ? null : SPContext.Current.Web);
			string text3 = string.Empty;
			if (sPWeb != null)
			{
				text3 = "?ctag=" + sPWeb.ClientTag.ToString(CultureInfo.InvariantCulture);
			}
			return text.Insert(num2, "-" + hashCode.ToString("X", CultureInfo.InvariantCulture)) + text3;
		}
		throw new ArgumentException();
	}

	internal static bool RenderDelta(HttpContext ctx)
	{
		if (ctx != null && !DeltaPage.IsStartPage && !SPMobileUtility.IsMobilePageRequest(ctx, ctx.Request.Browser) && RenderDeltaInternal(ctx) && SPContext.Current.Web != null)
		{
			return SPContext.Current.Web.EnableMinimalDownload;
		}
		return false;
	}

	internal static bool IsMDSEnabled(HttpContext ctx)
	{
		if (ctx != null && !DeltaPage.IsStartPage && !SPMobileUtility.IsMobilePageRequest(ctx, ctx.Request.Browser) && ContextCompatibilityLevel >= 15 && SPContext.Current != null && SPContext.Current.Web != null)
		{
			return SPContext.Current.Web.EnableMinimalDownload;
		}
		return false;
	}

	internal static bool IsAppWebUrl1(Uri appWebUrl, bool verifyAppDomain)
	{
		string appSiteDomainPrefix = null;
		string subscriptionName = null;
		string appSiteDomainId = null;
		string appWebDomainId = null;
		return IsAppWebUrl(appWebUrl, AppWebUrlParsing.None, ref appSiteDomainPrefix, ref subscriptionName, ref appSiteDomainId, ref appWebDomainId, verifyAppDomain);
	}

	internal static bool IsAppWebUrl2(Uri appWebUrl, ref string appSiteDomainPrefix)
	{
		string subscriptionName = null;
		string appSiteDomainId = null;
		string appWebDomainId = null;
		return IsAppWebUrl(appWebUrl, AppWebUrlParsing.AppSiteDomainPrefix, ref appSiteDomainPrefix, ref subscriptionName, ref appSiteDomainId, ref appWebDomainId, verifyAppDomain: true);
	}

	internal static bool IsAppWebUrl3(Uri appWebUrl, ref string appWebDomainId)
	{
		string appSiteDomainPrefix = null;
		string subscriptionName = null;
		string appSiteDomainId = null;
		return IsAppWebUrl(appWebUrl, AppWebUrlParsing.AppWebDomainId, ref appSiteDomainPrefix, ref subscriptionName, ref appSiteDomainId, ref appWebDomainId, verifyAppDomain: true);
	}

	internal static bool IsAppWebUrl4(Uri appWebUrl, ref string appSiteDomainPrefix, ref string appWebDomainId)
	{
		string subscriptionName = null;
		string appSiteDomainId = null;
		return IsAppWebUrl(appWebUrl, AppWebUrlParsing.AppSiteDomainPrefix | AppWebUrlParsing.AppWebDomainId, ref appSiteDomainPrefix, ref subscriptionName, ref appSiteDomainId, ref appWebDomainId, verifyAppDomain: true);
	}

	internal static bool IsAppWebUrl(Uri appWebUrl, AppWebUrlParsing parseFlags, ref string appSiteDomainPrefix, ref string subscriptionName, ref string appSiteDomainId, ref string appWebDomainId, bool verifyAppDomain)
	{
		string text = null;
		string host = appWebUrl.Host;
		int num = host.IndexOf('.');
		if (-1 == num || num + 1 >= host.Length)
		{
			return false;
		}
		if (verifyAppDomain && !IsConfiguredAppDomain(host.Substring(num + 1), appWebUrl.Port))
		{
			return false;
		}
		text = host.Substring(0, num);
		return SplitAppWebDomainPrefix(text, parseFlags, ref appSiteDomainPrefix, ref subscriptionName, ref appSiteDomainId, ref appWebDomainId);
	}

	internal static bool SplitAppWebDomainPrefix(string appWebDomainPrefix, AppWebUrlParsing parseFlags, ref string appSiteDomainPrefix, ref string subscriptionName, ref string appSiteDomainId, ref string appWebDomainId)
	{
		int num = appWebDomainPrefix.LastIndexOf('-');
		if (-1 == num)
		{
			return false;
		}
		bool flag = false;
		string text = appWebDomainPrefix;
		if (text.StartsWith("xn--", StringComparison.OrdinalIgnoreCase) && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.OdpIDN))
		{
			flag = true;
			text = UrlConverter.ConvertHostToUnicode(text, returnHostOnFailure: false);
			if (text == null)
			{
				ULS.SendTraceTag(5620485u, ULSCat.msoulscat_WSS_AppManagement, ULSTraceLevel.Unexpected, "The app web domain prefix {0} failed to convert to unicode", appWebDomainPrefix);
				throw new SPException(SPResource.GetString("IdnUrlConversionFailed"));
			}
			num = text.LastIndexOf('-');
			if (-1 == num)
			{
				return false;
			}
		}
		string text2 = text.Substring(num + 1);
		int length = text2.Length;
		if (14 == length)
		{
			if (!VerifyStringIsHex(14, text2))
			{
				return false;
			}
			if ((parseFlags & AppWebUrlParsing.AppSiteDomainPrefix) != AppWebUrlParsing.None)
			{
				appSiteDomainPrefix = text.Substring(0, text.Length - 8);
				if (flag)
				{
					appSiteDomainPrefix = UrlConverter.ConvertHostToAscii(appSiteDomainPrefix, returnHostOnFailure: false);
					if (appSiteDomainPrefix == null)
					{
						ULS.SendTraceTag(5620486u, ULSCat.msoulscat_WSS_AppManagement, ULSTraceLevel.Unexpected, "The app site domain prefix {0} failed to convert to ascii", appSiteDomainPrefix);
						throw new SPException(SPResource.GetString("IdnUrlConversionFailed"));
					}
				}
				if (AppWebUrlParsing.AppSiteDomainPrefix == parseFlags)
				{
					return true;
				}
			}
			if ((parseFlags & AppWebUrlParsing.AppSiteDomainId) != AppWebUrlParsing.None)
			{
				appSiteDomainId = text2.Substring(0, 6);
			}
			if ((parseFlags & AppWebUrlParsing.AppWebDomainId) != AppWebUrlParsing.None)
			{
				appWebDomainId = text2.Substring(6, 8);
			}
		}
		else
		{
			if (6 != length)
			{
				return false;
			}
			if (!VerifyStringIsHex(6, text2))
			{
				return false;
			}
			if ((parseFlags & AppWebUrlParsing.AppSiteDomainPrefix) != AppWebUrlParsing.None)
			{
				appSiteDomainPrefix = appWebDomainPrefix;
			}
			if ((parseFlags & AppWebUrlParsing.AppSiteDomainId) != AppWebUrlParsing.None)
			{
				appSiteDomainId = text2;
			}
		}
		if ((parseFlags & AppWebUrlParsing.SubscriptionName) != AppWebUrlParsing.None)
		{
			subscriptionName = text.Substring(0, num);
			if (flag)
			{
				string text3 = UrlConverter.ConvertHostToAscii(subscriptionName, returnHostOnFailure: false);
				if (text3 == null)
				{
					ULS.SendTraceTag(5620487u, ULSCat.msoulscat_WSS_AppManagement, ULSTraceLevel.Unexpected, "The app site domain prefix {0} failed to convert to ascii", text3);
					throw new SPException(SPResource.GetString("IdnUrlConversionFailed"));
				}
				subscriptionName = text3;
			}
		}
		return true;
	}

	internal static bool SplitAppSiteDomainPrefix(string appSiteDomainPrefix, ref string subscriptionName, ref string appSiteDomainId)
	{
		string appSiteDomainPrefix2 = null;
		string appWebDomainId = null;
		return SplitAppWebDomainPrefix(appSiteDomainPrefix, AppWebUrlParsing.SubscriptionName | AppWebUrlParsing.AppSiteDomainId, ref appSiteDomainPrefix2, ref subscriptionName, ref appSiteDomainId, ref appWebDomainId);
	}

	internal static bool IsConfiguredAppDomain(string strAppDomain, int port)
	{
		bool isFarmAppDomain;
		SPAppDomain appDomain;
		return IsConfiguredAppDomain(strAppDomain, port, out isFarmAppDomain, out appDomain);
	}

	internal static bool IsConfiguredAppDomain(string strAppDomain, int port, out bool isFarmAppDomain, out SPAppDomain appDomain)
	{
		isFarmAppDomain = true;
		appDomain = null;
		AppManagementService local = AppManagementService.Local;
		if (null == local)
		{
			return false;
		}
		if (string.Compare(strAppDomain, local.AppDomain, StringComparison.OrdinalIgnoreCase) == 0)
		{
			return true;
		}
		if (SPWebService.ContentService != null && SPWebService.ContentService.SupportMultipleAppDomains && SPFarm.Local != null)
		{
			SPAppDomain sPAppDomain = SPFarm.Local.AppDomainCollections.LookupAppDomain(strAppDomain);
			if (sPAppDomain != null)
			{
				if (sPAppDomain.Port != port)
				{
					Uri responseUri = sPAppDomain.Collection.WebApplication.GetResponseUri(sPAppDomain.UrlZone);
					if (responseUri.Port != port)
					{
						return false;
					}
				}
				isFarmAppDomain = false;
				appDomain = sPAppDomain;
				return true;
			}
		}
		return false;
	}

	internal static bool HaveMatchingAuthSchemes(SPIisSettings iisSettings1, SPIisSettings iisSettings2)
	{
		if (iisSettings1.AuthenticationMode == iisSettings2.AuthenticationMode && iisSettings1.AuthorizationFlags == iisSettings2.AuthorizationFlags && iisSettings1.UseBasicAuthentication == iisSettings2.UseBasicAuthentication && iisSettings1.UseClaimsAuthentication == iisSettings2.UseClaimsAuthentication)
		{
			if (!iisSettings1.UseClaimsAuthentication)
			{
				return true;
			}
			if (iisSettings1.ClaimsAuthenticationProviders.Count() == iisSettings2.ClaimsAuthenticationProviders.Count())
			{
				SPWindowsAuthenticationProvider sPWindowsAuthenticationProvider = null;
				SPFormsAuthenticationProvider sPFormsAuthenticationProvider = null;
				SPWindowsAuthenticationProvider sPWindowsAuthenticationProvider2 = null;
				SPFormsAuthenticationProvider sPFormsAuthenticationProvider2 = null;
				List<string> list = new List<string>();
				bool flag = true;
				bool flag2 = true;
				bool flag3 = true;
				foreach (SPAuthenticationProvider claimsAuthenticationProvider in iisSettings1.ClaimsAuthenticationProviders)
				{
					if (claimsAuthenticationProvider.GetType() == typeof(SPWindowsAuthenticationProvider))
					{
						sPWindowsAuthenticationProvider = (SPWindowsAuthenticationProvider)claimsAuthenticationProvider;
					}
					else if (claimsAuthenticationProvider.GetType() == typeof(SPFormsAuthenticationProvider))
					{
						sPFormsAuthenticationProvider = (SPFormsAuthenticationProvider)claimsAuthenticationProvider;
					}
					else if (claimsAuthenticationProvider.GetType() == typeof(SPTrustedAuthenticationProvider))
					{
						list.Add(((SPTrustedAuthenticationProvider)claimsAuthenticationProvider).Name);
					}
				}
				foreach (SPAuthenticationProvider claimsAuthenticationProvider2 in iisSettings2.ClaimsAuthenticationProviders)
				{
					if (claimsAuthenticationProvider2.GetType() == typeof(SPWindowsAuthenticationProvider))
					{
						sPWindowsAuthenticationProvider2 = (SPWindowsAuthenticationProvider)claimsAuthenticationProvider2;
					}
					else if (claimsAuthenticationProvider2.GetType() == typeof(SPFormsAuthenticationProvider))
					{
						sPFormsAuthenticationProvider2 = (SPFormsAuthenticationProvider)claimsAuthenticationProvider2;
					}
					else if (claimsAuthenticationProvider2.GetType() == typeof(SPTrustedAuthenticationProvider))
					{
						string name = ((SPTrustedAuthenticationProvider)claimsAuthenticationProvider2).Name;
						if (!list.Contains(name))
						{
							flag3 = false;
						}
						list.Remove(name);
					}
				}
				flag = (sPWindowsAuthenticationProvider == null && sPWindowsAuthenticationProvider2 == null) || (sPWindowsAuthenticationProvider != null && sPWindowsAuthenticationProvider2 != null && sPWindowsAuthenticationProvider.AllowAnonymous == sPWindowsAuthenticationProvider2.AllowAnonymous && sPWindowsAuthenticationProvider.AuthorizationFlags == sPWindowsAuthenticationProvider2.AuthorizationFlags && sPWindowsAuthenticationProvider.DisableKerberos == sPWindowsAuthenticationProvider2.DisableKerberos && sPWindowsAuthenticationProvider.UseBasicAuthentication == sPWindowsAuthenticationProvider2.UseBasicAuthentication && sPWindowsAuthenticationProvider.UseWindowsIntegratedAuthentication == sPWindowsAuthenticationProvider2.UseWindowsIntegratedAuthentication);
				flag2 = (sPFormsAuthenticationProvider == null && sPFormsAuthenticationProvider2 == null) || (sPFormsAuthenticationProvider != null && sPFormsAuthenticationProvider2 != null && string.Equals(sPFormsAuthenticationProvider.RoleProvider, sPFormsAuthenticationProvider2.RoleProvider, StringComparison.Ordinal) && string.Equals(sPFormsAuthenticationProvider.MembershipProvider, sPFormsAuthenticationProvider2.MembershipProvider, StringComparison.Ordinal));
				flag3 = flag3 && list.Count == 0;
				if (flag && flag2 && flag3)
				{
					return true;
				}
			}
		}
		return false;
	}

	internal static bool VerifyStringIsHex(int count, string toVerify)
	{
		for (int i = 0; i < count; i++)
		{
			char c = toVerify[i];
			if (c < '0' || (c > '9' && c < 'A') || (c > 'F' && c < 'a') || c > 'f')
			{
				return false;
			}
		}
		return true;
	}

	internal static string BuildAppSiteDomainPrefix(string subscriptionName, string appSiteDomainId)
	{
		if (!string.IsNullOrEmpty(subscriptionName) && !string.IsNullOrEmpty(appSiteDomainId))
		{
			if (subscriptionName.StartsWith("xn--", StringComparison.OrdinalIgnoreCase) && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.OdpIDN))
			{
				string text = UrlConverter.ConvertHostToUnicode(subscriptionName, returnHostOnFailure: false);
				if (text == null)
				{
					ULS.SendTraceTag(5620488u, ULSCat.msoulscat_WSS_AppManagement, ULSTraceLevel.Unexpected, "Subscription name {0} failed to convert to unicode", subscriptionName);
					throw new SPException(SPResource.GetString("IdnUrlConversionFailed"));
				}
				string text2 = text + "-" + appSiteDomainId;
				string text3 = UrlConverter.ConvertHostToAscii(text2, returnHostOnFailure: false);
				if (text3 == null)
				{
					ULS.SendTraceTag(5620489u, ULSCat.msoulscat_WSS_AppManagement, ULSTraceLevel.Unexpected, "The app site domain prefix {0} failed to convert to ascii", text2);
					throw new SPException(SPResource.GetString("IdnUrlConversionFailed"));
				}
				return text3;
			}
			return subscriptionName + "-" + appSiteDomainId;
		}
		return null;
	}

	internal static List<CssRegistrationRecord> OrderCss(List<CssRegistrationRecord> cssList)
	{
		List<CssRegistrationRecord> list = new List<CssRegistrationRecord>();
		List<CssRegistrationRecord> list2 = new List<CssRegistrationRecord>();
		foreach (CssRegistrationRecord css in cssList)
		{
			int index = list.Count;
			foreach (CssRegistrationRecord item in list)
			{
				if (item.After != null && Array.IndexOf(item.After, css.CssReference) != -1)
				{
					int num = list.IndexOf(item);
					if (num >= 0)
					{
						index = num;
						break;
					}
				}
			}
			list.Insert(index, css);
			List<CssRegistrationRecord> list3 = FixOrderedCssAfters(list, css, null);
			if (list3 != null)
			{
				list = list3;
				continue;
			}
			list.Remove(css);
			list2.Add(css);
		}
		list.AddRange(list2);
		return list;
	}

	internal static List<CssRegistrationRecord> FixOrderedCssAfters(List<CssRegistrationRecord> orderedCssList, CssRegistrationRecord recordMoved, CssRegistrationRecord rootOriginal)
	{
		if (orderedCssList == null || recordMoved == null)
		{
			return null;
		}
		if (recordMoved == rootOriginal)
		{
			return null;
		}
		if (rootOriginal == null)
		{
			rootOriginal = recordMoved;
		}
		int num = orderedCssList.IndexOf(recordMoved);
		int num2 = recordMoved.After.Length;
		List<CssRegistrationRecord> list = new List<CssRegistrationRecord>();
		for (int i = num + 1; i < orderedCssList.Count; i++)
		{
			CssRegistrationRecord cssRegistrationRecord = orderedCssList[i];
			if (Array.IndexOf(recordMoved.After, cssRegistrationRecord.CssReference) != -1)
			{
				num2--;
				list.Add(cssRegistrationRecord);
			}
			if (num2 == 0)
			{
				break;
			}
		}
		foreach (CssRegistrationRecord item in list)
		{
			orderedCssList.Remove(item);
		}
		orderedCssList.InsertRange(num, list);
		foreach (CssRegistrationRecord item2 in list)
		{
			orderedCssList = FixOrderedCssAfters(orderedCssList, item2, rootOriginal);
			if (orderedCssList == null)
			{
				return null;
			}
		}
		return orderedCssList;
	}

	internal static bool IsSafeSetupPath(string input, bool allowExtChar)
	{
		if (!string.IsNullOrEmpty(input))
		{
			bool flag = false;
			foreach (char c in input)
			{
				if (!char.IsLetterOrDigit(c) && c != '\\' && c != '-' && c != '_' && c != ' ' && (c != '.' || flag) && (!allowExtChar || c < '\u007f'))
				{
					return false;
				}
				flag = '.' == c;
			}
		}
		return true;
	}

	internal static string ConvertToLowercasePrintableASCII(CultureInfo culture, string value)
	{
		if (value == null)
		{
			return null;
		}
		value = value.ToLower(culture);
		Encoding encoding = Encoding.GetEncoding(20127, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback);
		byte[] bytes = encoding.GetBytes(value);
		if (bytes == null)
		{
			return string.Empty;
		}
		for (int i = 0; i < bytes.Length; i++)
		{
			if (bytes[i] < 32 || bytes[i] > 126)
			{
				throw new EncoderFallbackException(string.Format(CultureInfo.InvariantCulture, "Character 0x{0:x2} is not an ASCII printable character.", new object[1] { bytes[i] }));
			}
		}
		return encoding.GetString(bytes);
	}

	private static bool TryModifyCurrentResponseForUnauthorizedMDSRequest(HttpContext context, Uri currentUri)
	{
		ULS.SendTraceTag(2429513u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.VerboseEx, "SPUtility.TrySendResponseForUnauthorizedMDSRequest: Start");
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (null == currentUri)
		{
			throw new ArgumentNullException("currentUri");
		}
		bool result = false;
		try
		{
			ULS.SendTraceTag(2429514u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPUtility.TrySendResponseForUnauthorizedMDSRequest: calling SendResponseForUnauthorizedMDSRequest for input [Context.Url:'{0}'], [SPAlternateUrl:'{1}']", context.Request.Url, SPAlternateUrl.ContextUri);
			DeltaPage.ModifyCurrentResponseForUnauthorizedMDSRequest(context, currentUri.AbsoluteUri);
			result = true;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2429515u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "SPUtility.TrySendResponseForUnauthorizedMDSRequest: [currentLocation:{0}] throw an exception {1}", currentUri, ex);
		}
		finally
		{
			ULS.SendTraceTag(2429516u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.VerboseEx, "SPUtility.TrySendResponseForUnauthorizedMDSRequest: End");
		}
		return result;
	}

	private static bool IsCurrentRequestInitialMDSStartPage()
	{
		ULS.SendTraceTag(2429517u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.VerboseEx, "SPUtility.IsInitialMDSStartPageRequest: Start");
		bool flag = false;
		try
		{
			flag = DeltaPage.IsCurrentRequestInitialMDSStartPage();
			ULS.SendTraceTag(2429518u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPUtility.IsInitialMDSStartPageRequest: Returning {0} for input [SPAlternateUrl:'{1}']", flag, SPAlternateUrl.ContextUri);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2429519u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "SPUtility.IsInitialMDSStartPageRequest: throw an exception {0}", ex);
		}
		finally
		{
			ULS.SendTraceTag(2429520u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.VerboseEx, "SPUtility.IsInitialMDSStartPageRequest: End");
		}
		return flag;
	}

	internal static int GetNormalizedProductVersion(int productVersion)
	{
		switch (productVersion)
		{
		case 2:
		case 3:
		case 4:
		case 12:
		case 14:
		case 60:
			return 14;
		default:
			return productVersion;
		}
	}

	internal static string GetUserFriendlyProductVersion(int normalizedProductVersion)
	{
		switch (normalizedProductVersion)
		{
		case 14:
			return "2010";
		case 15:
			return "2013";
		case 16:
		case 17:
		case 18:
		case 19:
		case 20:
			ULS.SendTraceWithCallStackTag(2446337u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Future version '{0}' has become reality! Give it a public name.", normalizedProductVersion);
			break;
		default:
			ULS.SendTraceWithCallStackTag(2446338u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Unknown normalized product version '{0}'!", normalizedProductVersion);
			break;
		}
		return SPResource.GetString("UnknownProductVersion");
	}

	internal static string GetSymLinkTarget(string srcPath)
	{
		try
		{
			using FileStream fileStream = System.IO.File.OpenRead(srcPath);
			StringBuilder stringBuilder = new StringBuilder(256);
			SPKernel32.GetFinalPathNameByHandle(fileStream.SafeFileHandle.DangerousGetHandle(), stringBuilder, stringBuilder.Capacity, 0);
			return stringBuilder.ToString();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(3508434u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPUtility.GetSymLinkTarget {0}: throw an exception {1}", srcPath, ex.Message);
		}
		return string.Empty;
	}

	internal static IEnumerable<SPContentDatabase> GetAllContentDatabases(SPFarm farm)
	{
		if (farm == null)
		{
			throw new ArgumentNullException("farm");
		}
		SPWebServiceCollection source = new SPWebServiceCollection(farm);
		return source.SelectMany((SPWebService ws) => ws.WebApplications).SelectMany((SPWebApplication webApp) => webApp.ContentDatabases.OfType<SPContentDatabase>()).Distinct(contentDbEqualityComparer);
	}

	internal static IEnumerable<SPContentDatabase> GetAllProcessableContentDatabases(SPFarm farm)
	{
		return from db in GetAllContentDatabases(farm)
			where SPContentDatabaseLockManager.CanProcessContentDatabase(db)
			select db;
	}

	internal static IEnumerable<T> GetAllServiceApplicationProxies<T>(SPFarm farm) where T : SPServiceApplicationProxy
	{
		if (farm == null)
		{
			throw new ArgumentNullException("farm");
		}
		return farm.ServiceProxies.Where((SPServiceProxy serviceProxy) => serviceProxy != null).SelectMany((SPServiceProxy serviceProxy) => serviceProxy.ApplicationProxies).OfType<T>();
	}

	internal static string GetCurrentUserLoginName(SPWeb web)
	{
		string text = string.Empty;
		if (web != null && web.CurrentUser != null)
		{
			text = web.CurrentUser.LoginName;
			if (web.Site.WebApplication.UseClaimsAuthentication && SPClaimProviderManager.IsEncodedClaim(text))
			{
				SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(text);
				if (sPClaim != null)
				{
					text = sPClaim.Value;
				}
			}
		}
		return text;
	}

	internal static string GetUserIdentityForAppPermissions(SPWeb spWeb)
	{
		string text = null;
		if (spWeb != null)
		{
			if (spWeb.CurrentUser.UserToken.IsSystemAccount)
			{
				ULS.SendTraceTag(3526941u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "The System Account cannot perform this action.");
				throw new InvalidOperationException(SPResource.GetString("AppLifecycleOM_FarmAccountCannotPerformThisAction"));
			}
			return spWeb.CurrentUser.LoginName;
		}
		IClaimsIdentity claimsIdentityFromContext = SPSecurityContext.GetClaimsIdentityFromContext();
		if (claimsIdentityFromContext == null)
		{
			ULS.SendTraceTag(3526942u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "There is no claims identity. Please make sure the web application is configured to use Claims Authentication.");
			throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "NoClaimsIdentity"));
		}
		return SPClaimProviderManager.Local.GetUserIdentifierEncodedClaim(claimsIdentityFromContext.Name);
	}

	internal static bool ShouldBlockGrooveClient(HttpRequest request, SPWeb web)
	{
		if (request == null || web == null || !BlockGrooveFeatureEnabled() || !IsGrooveClientRequest(request.UserAgent) || web.WebTemplateId != 21 || web.CurrentUser == null || web.Site.Owner == null || web.CurrentUser.ID != web.Site.Owner.ID)
		{
			return false;
		}
		if (web.SiteSubscriptionSettingsCache.OptOutOfGrooveBlock)
		{
			return false;
		}
		ULS.SendTraceTag(8709075u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Blocked Groove Sync Client. SubscriptionID: {0}", (web.Site.SiteSubscription != null) ? web.Site.SiteSubscription.Id.Id : Guid.Empty);
		return true;
	}

	internal static bool BlockGrooveFeatureEnabled()
	{
		bool flag = false;
		flag = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.BlockODBGroove);
		if (SPFarm.CheckFlag(ServerDebugFlags.DisableBlockODBGroove))
		{
			flag = false;
		}
		else if (SPFarm.CheckFlag(ServerDebugFlags.EnableBlockODBGroove))
		{
			flag = true;
		}
		return flag;
	}

	internal static void SetRteRenderingFlag()
	{
		HttpContext current = HttpContext.Current;
		if (current != null)
		{
			current.Items["SPRteRendering"] = true;
		}
	}

	internal static bool DenyPermMaskGroupIdEnabled()
	{
		SPFarm local = SPFarm.Local;
		bool result = true;
		if (local != null)
		{
			ISet<int> serverDebugFlags = local.ServerDebugFlags;
			if (serverDebugFlags.Contains(26))
			{
				result = false;
			}
		}
		return result;
	}

	internal static bool CheckTraceCacheFilter()
	{
		if (!SPUtilityInternal.IsUserAuthenticated && SPAppRequestDiagnosticSettings.Local.ExcludeAnonymousFailuresInTraceCache)
		{
			return false;
		}
		return true;
	}

	internal static string GetUsageEntryClientTag(HttpContext context)
	{
		if (context == null || context.Request == null)
		{
			ULS.SendTraceTag(5580865u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Invalid parameter: HttpContext context or context.Request is null.");
			return null;
		}
		string text = context.Request.Headers["X-ClientService-ClientTag"];
		if (string.IsNullOrWhiteSpace(text) && !string.IsNullOrWhiteSpace(context.Request.Headers["X-MS-WF-RequestorId"]))
		{
			text = ((!Guid.TryParse(context.Request.Headers["X-MS-WF-RequestorId"], out var result)) ? ("MS-WF-REQ-" + GetShortGuid(Guid.Empty)) : ("MS-WF-REQ-" + GetShortGuid(result)));
		}
		return text;
	}

	internal static bool TryGetGridInformation(SPFarm farm, out string environmentType, out string environmentSubtype, out int networkId, out int farmId)
	{
		environmentType = null;
		environmentSubtype = null;
		networkId = 0;
		farmId = 0;
		if (farm != null && farm.InitializationSettings != null)
		{
			environmentType = farm.InitializationSettings.GetValue<string>("Deployment_TargetEnvironment");
			environmentSubtype = farm.InitializationSettings.GetValue<string>("Deployment_TargetEnvironmentSubtype");
			networkId = farm.InitializationSettings.GetValue<int>("GridNetworkId");
			farmId = farm.InitializationSettings.GetValue<int>("GridFarmId");
			return true;
		}
		return false;
	}

	internal static bool GetPropertyValueFromWebApplicationPropertyBag<T>(SPWebApplication webApplication, string key, out T propertyValue)
	{
		bool result = false;
		propertyValue = default(T);
		if (webApplication.Properties != null && webApplication.Properties.ContainsKey(key) && webApplication.Properties[key] is T)
		{
			propertyValue = (T)webApplication.Properties[key];
			result = true;
		}
		return result;
	}

	internal static string GetFunctionNameFromCallStackFlightOff(string callStack)
	{
		string result = null;
		if (!string.IsNullOrEmpty(callStack))
		{
			int[] array = new int[2]
			{
				callStack.LastIndexOf("Microsoft.SharePoint", StringComparison.Ordinal),
				callStack.LastIndexOf("Microsoft.Office", StringComparison.Ordinal)
			};
			int num = -1;
			for (int i = 0; i < array.Length; i++)
			{
				if (num < array[i])
				{
					num = array[i];
				}
			}
			if (num != -1)
			{
				string text = callStack.Substring(num);
				int num2 = text.IndexOf("\n", StringComparison.OrdinalIgnoreCase);
				result = ((num2 == -1) ? text : text.Substring(0, num2));
			}
		}
		return result;
	}

	internal static string GetFunctionNameFromCallStackFlightOn(string callStack)
	{
		if (string.IsNullOrEmpty(callStack))
		{
			return null;
		}
		string result = null;
		int num = 0;
		Match match = Regex.Match(callStack, "([A-Z][A-z]*\\.)+(TransferToErrorPage|RedirectToErrorPage)\\(", RegexOptions.RightToLeft);
		if (match.Success)
		{
			callStack = callStack.Substring(match.Index);
		}
		match = Regex.Match(callStack, "\\sat\\s([A-Z][A-z]*\\.)+\\w+\\(", RegexOptions.Compiled);
		if (match.Success)
		{
			callStack = callStack.Substring(match.Index);
		}
		int[] array = new int[3]
		{
			callStack.IndexOf("Microsoft.SharePoint", StringComparison.Ordinal),
			callStack.IndexOf("Microsoft.Office", StringComparison.Ordinal),
			callStack.IndexOf("Microsoft.Online", StringComparison.Ordinal)
		};
		num = callStack.Length;
		for (int i = 0; i < array.Length; i++)
		{
			if (array[i] != -1 && num > array[i])
			{
				num = array[i];
			}
		}
		if (num != callStack.Length)
		{
			int num2 = callStack.IndexOf("\n", num, StringComparison.OrdinalIgnoreCase);
			result = ((num2 == -1) ? callStack.Substring(num) : callStack.Substring(num, num2 - num));
		}
		else if (match.Success)
		{
			num = 4;
			int num3 = callStack.IndexOf("\n", num, StringComparison.OrdinalIgnoreCase);
			result = ((num3 == -1) ? callStack.Substring(num) : callStack.Substring(num, num3 - num));
		}
		return result;
	}

	internal static bool IsRequestToAuthPage(HttpContext context)
	{
		if (context == null)
		{
			ThrowArgumentExceptionWithTraceTag(6128288u, ULSCat.msoulscat_WSS_Auth, "context", typeof(ArgumentNullException));
		}
		if (context.Request == null)
		{
			return false;
		}
		string filePath = context.Request.FilePath;
		if (StsStartsWith(filePath, "/_login/") || StsStartsWith(filePath, "/_forms/") || StsStartsWith(filePath, "/_trust/") || StsStartsWith(filePath, "/_windows/"))
		{
			Uri contextUri = SPAlternateUrl.GetContextUri(context);
			if (null == contextUri)
			{
				ULS.SendTraceTag(6128289u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "The request file path {0} is to an auth page. Unable to obtain the context Uri.", filePath);
			}
			else
			{
				ULS.SendTraceTag(6128290u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "The request {0} is using file path {1} that is to an auth page.", contextUri.ToString(), filePath);
			}
			return true;
		}
		return false;
	}

	internal static string GetIPAddress(HttpContext context)
	{
		if (context == null || context.Request == null)
		{
			return string.Empty;
		}
		string text = context.Request.Headers["X-FD-ClientIp"];
		if (string.IsNullOrEmpty(text))
		{
			text = context.Request.Headers["X-Forwarded-For"];
		}
		if (string.IsNullOrEmpty(text))
		{
			text = context.Request.ServerVariables["REMOTE_ADDR"];
		}
		if (text == null)
		{
			text = string.Empty;
		}
		return text;
	}

	internal static bool ShouldRestrictUnmanagedSyncClient(HttpRequest request, SPWeb web)
	{
		bool result = false;
		if (request == null || web == null)
		{
			return result;
		}
		if (IsRestrictSyncClientEnabledForGrooveClient(request, web))
		{
			string text = request.Headers["X-MachineId"];
			string text2 = request.Headers["X-MachineDomainInfo"];
			if (!CheckIsTrustedDomain(request, web))
			{
				ULS.SendTraceTag(7215250u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Blocked Sync Client  SubscriptionID: {0}, DomainGuid: {1}, MachineID: {2}", web.Site.SafeSubScriptionId, text2, text);
				WriteSyncClientRealiabilityLogs(SyncClientAuditLogs.Block_Sync_Client, TaggingUtilities.ReserveTag(7206468u), web, request);
				return true;
			}
			ULS.SendTraceTag(7215251u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Allowed Sync Client  SubscriptionID: {0}, DomainGuid: {1}, MachineID: {2}", web.Site.SafeSubScriptionId, text2, text);
			WriteSyncClientRealiabilityLogs(SyncClientAuditLogs.Allow_Sync_Client, TaggingUtilities.ReserveTag(7206469u), web, request);
			return false;
		}
		return false;
	}

	internal static bool IsRestrictSyncClientEnabledForGrooveClient(HttpRequest request, SPWeb web)
	{
		bool result = false;
		if (request == null || web == null)
		{
			return result;
		}
		if (web.SiteSubscriptionSettingsCache.CheckDomainJoined && IsGrooveClientRequest(request.UserAgent))
		{
			result = true;
			ULS.SendTraceTag(7153692u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Tenant enabled block sync client with SubscriptionID : {0} ", web.Site.SafeSubScriptionId);
		}
		return result;
	}

	internal static bool IsGrooveClientRequest(string userAgent)
	{
		bool result = false;
		if (userAgent != null && userAgent.Contains("Microsoft Office SkyDrive Pro"))
		{
			result = true;
		}
		return result;
	}

	internal static bool CheckIsTrustedDomain(HttpRequest request, SPWeb web)
	{
		bool result = false;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Block_Sync", TaggingUtilities.ReserveTag(7153693u), TaggingUtilities.ReserveTag(7153694u), TaggingUtilities.ReserveTag(0u));
		if (request == null || web == null)
		{
			string text = "CheckIsTrustedDomain: Block Sync client: HttpRequest or web is null";
			ULS.SendTraceTag(7153695u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, text);
			ULSEvent.eventBlockSyncClient_NullObject.Send(text);
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7153696u), text);
			return result;
		}
		string text2 = request.Headers["X-MachineDomainInfo"];
		Guid result2;
		bool flag = Guid.TryParse(text2, out result2);
		if (string.IsNullOrEmpty(text2) && !flag)
		{
			ULS.SendTraceTag(7215252u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Block Sync client: Domain information not in Header SubscriptionID: {0}", web.Site.SafeSubScriptionId);
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7153697u), "Blocking sync client as header missing domain info.");
			return result;
		}
		List<Guid> trustedDomainList = GetTrustedDomainList(web);
		if (trustedDomainList.Count <= 0)
		{
			string text3 = string.Format(CultureInfo.InvariantCulture, "Block Sync client: Domain guid not configured in Subsettings SubscriptionID: {0}, HeaderGuid: {1}", new object[2]
			{
				web.Site.SafeSubScriptionId,
				result2.ToString()
			});
			ULS.SendTraceTag(7215253u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, text3);
			ULSEvent.eventBlockSyncClient_NoDomainGuid.Send(text3);
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7153698u), "No Domain GUID", new Dictionary<string, object>
			{
				{
					"SiteSubscription",
					web.Site.SafeSubScriptionId
				},
				{ "HeaderGuid", result2 }
			});
			return result;
		}
		foreach (Guid item in trustedDomainList)
		{
			if (result2.Equals(item))
			{
				ULS.SendTraceTag(7153699u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Allow Sync Client: Domain Match SubscriptionID : {0}, HeaderDomainGuid: {1}, Configured DomainGuid: {2} ", web.Site.SafeSubScriptionId, result2.ToString(), item.ToString());
				result = true;
				break;
			}
		}
		sPReliabilityMonitor.Success(new Dictionary<string, object>
		{
			{ "HeaderGuid", text2 },
			{
				"SubscriptionID",
				web.Site.SafeSubScriptionId
			}
		});
		return result;
	}

	internal static List<Guid> GetTrustedDomainList(SPWeb web)
	{
		string value = string.Empty;
		List<Guid> result = new List<Guid>();
		if (web.Site.SiteSubscription == null)
		{
			ULS.SendTraceTag(7153728u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Site subscription is null.");
			ULSEvent.eventBlockSyncClient_NullObject.Send("Site subscription is null.");
			return result;
		}
		try
		{
			SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(web.Site.SiteSubscription);
			if (settings == null)
			{
				return result;
			}
			if (settings.TryGetProperty("AllowedDomainListForSyncClient", out value) && !string.IsNullOrEmpty(value))
			{
				ULS.SendTraceTag(7215254u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Fetected domain list {0} for subscription id {1}", value, web.Site.SafeSubScriptionId);
				return GetParsedGuidList(value.Split(';'), web.Site.SafeSubScriptionId);
			}
		}
		catch (Exception ex)
		{
			string text = string.Format(CultureInfo.InvariantCulture, "Calling the subscription settings service failed. Site: {0} Subscription: {1} - {2}", new object[3]
			{
				web.Site.ID,
				web.Site.SafeSubScriptionId,
				ex.ToString()
			});
			ULS.SendTraceTag(7153729u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, text);
			ULSEvent.eventBlockSyncClient_NullObject.Send(text);
		}
		return result;
	}

	internal static List<Guid> GetParsedGuidList(string[] domainGuids, Guid id)
	{
		List<Guid> list = new List<Guid>();
		if (domainGuids.Length <= 0)
		{
			ULS.SendTraceTag(7215255u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Domain guid not set for subscription id {0}", id);
			return list;
		}
		foreach (string text in domainGuids)
		{
			if (!Guid.TryParse(text, out var result))
			{
				ULS.SendTraceTag(7215256u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "{0} not valid guid, parsing failed for subscription id {1}", text, id);
			}
			else
			{
				list.Add(result);
			}
		}
		return list;
	}

	private static void WriteSyncClientRealiabilityLogs(SyncClientAuditLogs auditLogs, uint tag, SPWeb web, HttpRequest request)
	{
		try
		{
			if (web == null || request == null)
			{
				ULS.SendTraceTag(7215257u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "WriteSyncClientRealiabilityLogs: Null object HttpRequest or Web");
				return;
			}
			string text = request.Headers["X-MachineId"];
			string text2 = request.Headers["X-MachineDomainInfo"];
			Guid result = default(Guid);
			Guid result2 = default(Guid);
			if (!string.IsNullOrEmpty(text) && !Guid.TryParse(text, out result))
			{
				ULS.SendTraceTag(7996959u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Unexpected, "A MachineId value was present in the header, but was discarded since it could not be parsed as a guid");
			}
			if (!string.IsNullOrEmpty(text2) && !Guid.TryParse(text2, out result2))
			{
				ULS.SendTraceTag(7996960u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Unexpected, "A domainGuid value was present in the header, but was discarded since it could not be parsed as a guid");
			}
			string text3 = "";
			switch (auditLogs)
			{
			case SyncClientAuditLogs.Block_Sync_Client:
				text3 = Microsoft.Office.Audit.Schema.SharePoint.SharePointAuditOperation.UnmanagedSyncClientBlocked.ToString();
				break;
			case SyncClientAuditLogs.Allow_Sync_Client:
				text3 = Microsoft.Office.Audit.Schema.SharePoint.SharePointAuditOperation.ManagedSyncClientAllowed.ToString();
				break;
			}
			if (string.IsNullOrEmpty(text3))
			{
				ULS.SendTraceTag(7215258u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "WriteSyncClientRealiabilityLogs: null or empty engagementName SubscriptionID : {0}", web.Site.SafeSubScriptionId.ToString());
				return;
			}
			SPReliabilityMonitorBase.WriteUsageTag(tag, text3, null, web.Site.SafeSubScriptionId, new Dictionary<string, object>
			{
				{ "DomainGuid: ", result2 },
				{ "MachineID:", result }
			});
			Microsoft.Office.Audit.Schema.SLAPI.SharePoint.SharePointAuditRecord sharePointAuditRecord = new Microsoft.Office.Audit.Schema.SLAPI.SharePoint.SharePointAuditRecord();
			Dictionary<string, KeyValuePair<bool, string>> properties = new Dictionary<string, KeyValuePair<bool, string>>();
			sharePointAuditRecord.MachineDomainInfo = result2.ToString();
			sharePointAuditRecord.MachineId = result.ToString();
			sharePointAuditRecord.ItemType = Microsoft.Office.Audit.Schema.SLAPI.SharePoint.ItemType.DocumentLibrary.ToString();
			sharePointAuditRecord.Site = web.Site.ID;
			sharePointAuditRecord.Operation = text3;
			SPAuditLog.WriteAudit(sharePointAuditRecord, properties);
			ULS.SendTraceTag(7215259u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "WriteSyncClientRealiabilityLogs: Realiability Logs for engagementName {0}, SubscriptionID : {1} ", text3, web.Site.SafeSubScriptionId.ToString());
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7215260u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Failed to log reliability logs with exception: {0}", ex.ToString());
		}
	}

	internal static bool IsSandboxedCodeActivationCapabilityFlighted()
	{
		if (!DarkDeploymentUtility.IsFeatureEnabledEx(ExpFeatureId.SandboxedCodeActivationCapability))
		{
			ULS.SendTraceTag(7455810u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SandboxedCodeActivationCapability flight is disabled");
			return false;
		}
		ULS.SendTraceTag(7455811u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SandboxedCodeActivationCapability flight is enabled");
		return true;
	}

	internal static string CreateSandboxCodeActivationCapabilityMessage(bool asHtml)
	{
		string text = null;
		text = ((!SPGlobal.IsSPO) ? "https://msdn.microsoft.com/en-us/library/office/microsoft.sharepoint.spsite.aspx" : "https://technet.microsoft.com/en-us/library/fp161394.aspx");
		if (asHtml)
		{
			string text2 = string.Format(CultureInfo.InvariantCulture, "<a href=\"{0}\">", new object[1] { text });
			return string.Format(CultureInfo.CurrentUICulture, WebPartPageResource.GetString("SandboxedCodeActivationUpgradeNotAllowedHtmlLinkMessage"), new object[2] { text2, "</a>" });
		}
		return string.Format(CultureInfo.CurrentUICulture, SPResource.GetString("SandboxedCodeActivationUpgradeNotAllowedCmdlineMessage"), new object[1] { text });
	}

	internal static bool IsAppWithFullControl()
	{
		bool result = false;
		SPAppRequestContext current = SPAppRequestContext.Current;
		SPAppPrincipalTenantPermissionInfo tenantPermissionInfo = current.GetTenantPermissionInfo(SPServiceContext.Current, new Guid("f81d8446-53a4-4752-a2d4-834f87a2e267"));
		if (tenantPermissionInfo != null)
		{
			byte[] permBinary = tenantPermissionInfo.GetPermBinary();
			if (permBinary != null)
			{
				int num = BitConverter.ToInt32(permBinary, 0);
				result = num == 5;
			}
		}
		return result;
	}

	internal static void ProvisionWikiPageHomePage(SPFile wikiPage)
	{
		SPListItem homeItem;
		SPWeb webFromWikiPage = GetWebFromWikiPage(wikiPage, out homeItem);
		string serverRelativeUrl = webFromWikiPage.ServerRelativeUrl;
		if (serverRelativeUrl.EndsWith("/"))
		{
			serverRelativeUrl = serverRelativeUrl.Substring(0, serverRelativeUrl.Length - 1);
		}
		int num = 0;
		if (webFromWikiPage.Site.CompatibilityLevel >= 15)
		{
			num = 1;
		}
		string[] array = new string[num + 1];
		using (SPLimitedWebPartManager sPLimitedWebPartManager = wikiPage.GetLimitedWebPartManager(PersonalizationScope.Shared))
		{
			SPList sharedDocumentsList = GetSharedDocumentsList(webFromWikiPage);
			if (sharedDocumentsList != null)
			{
				if (webFromWikiPage.Site.CompatibilityLevel >= 15)
				{
					foreach (Microsoft.SharePoint.WebPartPages.WebPart webPart in sPLimitedWebPartManager.WebParts)
					{
						if (webPart is XsltListViewWebPart xsltListViewWebPart && xsltListViewWebPart.ListId == sharedDocumentsList.ID)
						{
							return;
						}
					}
				}
				array[num] = RenderListViewWebPartForWikiPage(sharedDocumentsList, sPLimitedWebPartManager, bHasFeed: false);
				if (webFromWikiPage.Site.CompatibilityLevel >= 15)
				{
					num--;
					array[num] = RenderGettingStartedWebpartForWikiPage(sPLimitedWebPartManager);
				}
			}
		}
		StringBuilder stringBuilder = new StringBuilder();
		StringBuilder stringBuilder2 = new StringBuilder();
		StringBuilder stringBuilder3 = new StringBuilder();
		string value = "100%";
		string value2 = "1";
		if (webFromWikiPage.Site.CompatibilityLevel < 15)
		{
			value = "66.6%";
			value2 = "2";
		}
		stringBuilder.Append("\r\n                <table id=\"layoutsTable\" style=\"width: 100%\">\r\n                    <tbody>\r\n                        <tr style=\"vertical-align:top\">");
		stringBuilder2.Append("\r\n                            <td style=\"width: ");
		stringBuilder2.Append(value);
		stringBuilder2.Append("; padding:0px;\">\r\n        <div class=\"ms-rte-layoutszone-outer\" style=\"width:100%\">\r\n          <div class=\"ms-rte-layoutszone-inner\" style=\"min-height:60px;word-wrap:break-word;margin:0px;border:0px;\">");
		if (webFromWikiPage.Site.CompatibilityLevel < 15)
		{
			stringBuilder2.Append("<h1 class=\"ms-rteElement-H1B\" style=\"margin-bottom:0px;\"><span><span>");
			stringBuilder2.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiPageHomePageContent_Part1;", "core", webFromWikiPage.Language)));
			stringBuilder2.Append("\r\n                                        </span></span></h1>\r\n                                        <p>&#160;</p>\r\n                                        <p>");
			stringBuilder2.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiPageHomePageContent_Part2;", "core", webFromWikiPage.Language)));
			stringBuilder2.Append("\r\n                                        </p>\r\n                                        <p>&#160;</p>");
		}
		for (int i = 0; i < array.Length; i++)
		{
			if (!string.IsNullOrEmpty(array[i]))
			{
				if (webFromWikiPage.Site.CompatibilityLevel < 15)
				{
					stringBuilder2.Append("<span><span>");
				}
				stringBuilder2.Append(array[i]);
				if (webFromWikiPage.Site.CompatibilityLevel < 15)
				{
					stringBuilder2.Append("</span></span>");
					stringBuilder2.Append("<p>&#160;</p>");
				}
			}
		}
		if (webFromWikiPage.Site.CompatibilityLevel < 15)
		{
			stringBuilder2.Append("\r\n            <p>&#160;</p>\r\n            <p>&#160;</p>");
		}
		stringBuilder2.Append("\r\n          </div>\r\n        </div>\r\n      </td>");
		if (webFromWikiPage.Site.CompatibilityLevel < 15)
		{
			stringBuilder3.Append("\r\n                            <td style=\"width: 33.3%\">\r\n                    <div class=\"ms-rte-layoutszone-outer\" style=\"width: 100%\">\r\n                        <div class=\"ms-rte-layoutszone-inner\" style=\"min-height: 60px; word-wrap: break-word\">\r\n                            <p class=\"ms-rteThemeForeColor-5-5\" style=\"text-align: left; font-size: 10pt\">");
			stringBuilder3.Append("<img style=\"margin: 5px\" alt=\"");
			stringBuilder3.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiPageHomePageContent_ImgAlt;", "core", webFromWikiPage.Language)));
			stringBuilder3.Append("\" src=\"/_layouts/images/homepageSamplePhoto.jpg\" />");
			stringBuilder3.Append("</p>\r\n                            <p>&#160;</p>\r\n                            <p>&#160;</p>\r\n                            <span><span>");
			string webLayoutsFolder = GetWebLayoutsFolder(webFromWikiPage);
			webLayoutsFolder = SPHttpUtility.UrlPathEncode(webLayoutsFolder, allowHashParameter: false);
			stringBuilder3.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiPageHomePage_CustomizeSiteTitle;", "core", webFromWikiPage.Language)));
			stringBuilder3.Append("\r\n                            </span></span>\r\n                            <span>\r\n                                <table width=\"100%\" class=\"ms-rteTable-0\" style=\"font-size: ");
			stringBuilder3.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiHomeLinkListFontSize;", "core", webFromWikiPage.Language)));
			stringBuilder3.Append("pt\" cellspacing=\"0\">\r\n                                    <tbody>\r\n                                        <tr class=\"ms-rteTableEvenRow-0\" style=\"font-size: 1pt\">\r\n                                            <td class=\"ms-rteTableEvenCol-0\" style=\"width: 20px; height: 4px;\r\n                                                font-size: 1pt\">\r\n                                            </td>\r\n                                            <td class=\"ms-rteTableOddCol-0\" style=\"height: 4px; font-size: 1pt\">\r\n                                            </td>\r\n                                        </tr>\r\n                                        <tr class=\"ms-rteTableOddRow-0\" style=\"font-size: ");
			stringBuilder3.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiHomeLinkListFontSize;", "core", webFromWikiPage.Language)));
			stringBuilder3.Append("pt\">\r\n                                            <td class=\"ms-rteTableEvenCol-0\" style=\"width: 20px; height: 20px\">\r\n                                                <span class=\"s4-clust ms-rteKeepStyles\" style=\"position: relative; width: ");
			stringBuilder3.Append(16);
			stringBuilder3.Append("px; display: inline-block; height: ");
			stringBuilder3.Append(16);
			stringBuilder3.Append("px;\r\n                                                    overflow: hidden\">\r\n                                                    <img class=\"ms-rteKeepStyles\" style=\"position: absolute; border-right-width: 0px; border-top-width: 0px; border-bottom-width: 0px;\r\n                                                        border-left-width: 0px; top: -");
			stringBuilder3.Append(481);
			stringBuilder3.Append("px !important; left: ");
			stringBuilder3.Append(0);
			stringBuilder3.Append("px !important\" alt=\"");
			stringBuilder3.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiPageHomePage_ShareSite;", "core", webFromWikiPage.Language)));
			stringBuilder3.Append("\"\r\n                                                        src=\"");
			stringBuilder3.Append("/_layouts/15/images/fgimg.png?rev=40");
			stringBuilder3.Append("\" />\r\n                                                </span>\r\n                                            </td>\r\n                                            <td class=\"ms-rteTableOddCol-0\" style=\"height: 20px\">\r\n                                                <a href=\"");
			stringBuilder3.Append(webLayoutsFolder);
			stringBuilder3.Append("user.aspx\"><font color=\"#0072bc\">");
			stringBuilder3.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiPageHomePage_ShareSite;", "core", webFromWikiPage.Language)));
			stringBuilder3.Append("</font></a>\r\n                                            </td>\r\n                                        </tr>\r\n                                        <tr class=\"ms-rteTableEvenRow-0\" style=\"font-size: ");
			stringBuilder3.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiHomeLinkListFontSize;", "core", webFromWikiPage.Language)));
			stringBuilder3.Append("pt\">\r\n                                            <td class=\"ms-rteTableEvenCol-0\" style=\"width: 20px; height: 20px\">\r\n                                                <span class=\"s4-clust ms-rteKeepStyles\" style=\"position: relative; width: ");
			stringBuilder3.Append(16);
			stringBuilder3.Append("px; display: inline-block; height: ");
			stringBuilder3.Append(16);
			stringBuilder3.Append("px;\r\n                                                    overflow: hidden\">\r\n                                                    <img class=\"ms-rteKeepStyles\" style=\"position: absolute; border-right-width: 0px; border-top-width: 0px; border-bottom-width: 0px;\r\n                                                        border-left-width: 0px; top: -");
			stringBuilder3.Append(58);
			stringBuilder3.Append("px !important; left: ");
			stringBuilder3.Append(0);
			stringBuilder3.Append("px !important\" alt=\"");
			stringBuilder3.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiPageHomePage_PickTheme;", "core", webFromWikiPage.Language)));
			stringBuilder3.Append("\"\r\n                                                        src=\"");
			stringBuilder3.Append("/_layouts/15/images/fgimg.png?rev=40");
			stringBuilder3.Append("\" />\r\n                                                </span>\r\n                                            </td>\r\n                                            <td class=\"ms-rteTableOddCol-0\" style=\"height: 20px\">\r\n                                                <a href=\"");
			stringBuilder3.Append(webLayoutsFolder);
			stringBuilder3.Append("themeweb.aspx\"><font color=\"#0072bc\">");
			stringBuilder3.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiPageHomePage_PickTheme;", "core", webFromWikiPage.Language)));
			stringBuilder3.Append("</font></a>\r\n                                            </td>\r\n                                        </tr>\r\n                                        <tr class=\"ms-rteTableOddRow-0\" style=\"font-size: ");
			stringBuilder3.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiHomeLinkListFontSize;", "core", webFromWikiPage.Language)));
			stringBuilder3.Append("pt\">\r\n                                            <td class=\"ms-rteTableEvenCol-0\" style=\"width: 20px; height: 20px\">\r\n                                                <span class=\"s4-clust ms-rteKeepStyles\" style=\"position: relative; width: ");
			stringBuilder3.Append(16);
			stringBuilder3.Append("px; display: inline-block; height: ");
			stringBuilder3.Append(16);
			stringBuilder3.Append("px;\r\n                                                    overflow: hidden\">\r\n                                                    <img class=\"ms-rteKeepStyles\" style=\"position: absolute; border-right-width: 0px; border-top-width: 0px; border-bottom-width: 0px;\r\n                                                        border-left-width: 0px; top: -");
			stringBuilder3.Append(465);
			stringBuilder3.Append("px !important; left: ");
			stringBuilder3.Append(0);
			stringBuilder3.Append("px !important\" alt=\"");
			stringBuilder3.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiPageHomePage_SetSiteDescIcon;", "core", webFromWikiPage.Language)));
			stringBuilder3.Append("\"\r\n                                                        src=\"");
			stringBuilder3.Append("/_layouts/15/images/fgimg.png?rev=40");
			stringBuilder3.Append("\" />\r\n                                                </span>\r\n                                            </td>\r\n                                            <td class=\"ms-rteTableOddCol-0\" style=\"height: 20px\">\r\n                                                <a href=\"");
			stringBuilder3.Append(webLayoutsFolder);
			stringBuilder3.Append("prjsetng.aspx\"><font color=\"#0072bc\">");
			stringBuilder3.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiPageHomePage_SetSiteDescIcon;", "core", webFromWikiPage.Language)));
			stringBuilder3.Append("</font></a>\r\n                                            </td>\r\n                                        </tr>\r\n                                        <tr class=\"ms-rteTableEvenRow-0\" style=\"font-size: ");
			stringBuilder3.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiHomeLinkListFontSize;", "core", webFromWikiPage.Language)));
			stringBuilder3.Append("pt\">\r\n                                            <td class=\"ms-rteTableEvenCol-0\" style=\"width: 20px; height: 20px\">\r\n                                                <span class=\"s4-clust ms-rteKeepStyles\" style=\"position: relative; width: ");
			stringBuilder3.Append(16);
			stringBuilder3.Append("px; display: inline-block; height: ");
			stringBuilder3.Append(16);
			stringBuilder3.Append("px;\r\n                                                    overflow: hidden\">\r\n                                                    <img class=\"ms-rteKeepStyles\" style=\"position: absolute; border-right-width: 0px; border-top-width: 0px; border-bottom-width: 0px;\r\n                                                        border-left-width: 0px; top: -");
			stringBuilder3.Append(74);
			stringBuilder3.Append("px !important; left: ");
			stringBuilder3.Append(0);
			stringBuilder3.Append("px !important\" alt=\"");
			stringBuilder3.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiPageHomePage_CustomizeQuickLaunch;", "core", webFromWikiPage.Language)));
			stringBuilder3.Append("\"\r\n                                                        src=\"");
			stringBuilder3.Append("/_layouts/15/images/fgimg.png?rev=40");
			stringBuilder3.Append("\" />\r\n                                                </span>\r\n                                            </td>\r\n                                            <td class=\"ms-rteTableOddCol-0\" style=\"height: 20px; font-size: ");
			stringBuilder3.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiHomeLinkListFontSize;", "core", webFromWikiPage.Language)));
			stringBuilder3.Append("pt\">\r\n                                                <a href=\"");
			stringBuilder3.Append(webLayoutsFolder);
			stringBuilder3.Append("quiklnch.aspx\"><font color=\"#0072bc\">");
			stringBuilder3.Append(SPHttpUtility.HtmlEncode(GetLocalizedString("$Resources:core,WikiPageHomePage_CustomizeQuickLaunch;", "core", webFromWikiPage.Language)));
			stringBuilder3.Append("</font></a>\r\n                                            </td>\r\n                                        </tr>\r\n                                    </tbody>\r\n                                </table>\r\n                            </span>\r\n                        </div>\r\n                    </div>\r\n                </td>");
		}
		stringBuilder.Append(stringBuilder2.ToString());
		stringBuilder.Append(stringBuilder3.ToString());
		stringBuilder.Append("\r\n            </tr>\r\n        </tbody>\r\n    </table>\r\n    <span id=\"layoutsData\" style=\"display: none\">false,false,");
		stringBuilder.Append(value2);
		stringBuilder.Append("</span>");
		homeItem["WikiField"] = stringBuilder.ToString();
		homeItem.UpdateOverwriteVersion();
	}

	internal static Guid TryGetSiteSubscriptionIdFromSiteId(Guid siteId)
	{
		try
		{
			return SPSiteCache.LookupById(siteId, SPFarm.LocalOrThrow)?.SiteSubscriptionId ?? Guid.Empty;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8761627u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Failed to find site subscription id for site id {0}. The site may not exist. Exception will be ignored. Exception is: {0}", ex.ToString());
		}
		return Guid.Empty;
	}

	internal static string GetLayoutsFolder(int compatibilityLevel)
	{
		string text = "_layouts";
		if (compatibilityLevel >= 15)
		{
			text = text + "/" + compatibilityLevel;
		}
		return text;
	}

	public static string GetLayoutsFolder(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		return GetLayoutsFolder(site.CompatibilityLevel);
	}

	public static string GetLayoutsFolder(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return GetLayoutsFolder(web.Site.CompatibilityLevel);
	}

	internal static bool IsValidLayoutsUriCompatibilityLevel(int compatibilityLevel)
	{
		bool result = false;
		if (14 == compatibilityLevel || 15 == compatibilityLevel)
		{
			result = true;
		}
		return result;
	}

	internal static bool IsLayoutsUriPathValid(int compatibilityLevel, string path)
	{
		if (string.IsNullOrEmpty(path))
		{
			ULS.SendTraceTag(8741666u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "IsLayoutUriPathValid: Argument 'path' is null or empty.");
			throw new ArgumentNullException("path");
		}
		bool result = false;
		if (!IsValidLayoutsUriCompatibilityLevel(compatibilityLevel))
		{
			result = false;
		}
		else if (14 == compatibilityLevel)
		{
			if (path.StartsWith("/" + GetLayoutsFolder(14) + "/", StringComparison.OrdinalIgnoreCase) && !path.StartsWith("/" + GetLayoutsFolder(15) + "/", StringComparison.OrdinalIgnoreCase))
			{
				result = true;
			}
		}
		else if (path.StartsWith("/" + GetLayoutsFolder(compatibilityLevel) + "/", StringComparison.OrdinalIgnoreCase))
		{
			result = true;
		}
		return result;
	}

	internal static string GetImagesRoot(SPSite site)
	{
		return "/" + GetLayoutsFolder(site) + "/images/";
	}

	public static string GetWebLayoutsFolder(SPWeb web)
	{
		return SPUrlUtility.CombineUrl(web.Url, GetLayoutsFolder(web.Site) + "/");
	}

	internal static string GetNonAppDomainWebLayoutsFolder(SPWeb web)
	{
		Uri uri = new Uri(web.NonHostHeaderUrl);
		Uri uri2 = new Uri(web.Url);
		UriBuilder uriBuilder = new UriBuilder(uri.Scheme, uri.Host, uri.Port, uri2.AbsolutePath);
		return SPUrlUtility.CombineUrl(uriBuilder.Uri.ToString(), GetLayoutsFolder(web.Site) + "/");
	}

	internal static string GetControlTemplatesFolder(int compatibilityLevel)
	{
		string text = "_controltemplates";
		if (compatibilityLevel >= 15)
		{
			text = text + "/" + compatibilityLevel;
		}
		return text;
	}

	public static string GetControlTemplatesFolder(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		return GetControlTemplatesFolder(site.CompatibilityLevel);
	}

	internal static string GetListItemDisplayFormPrefix(SPWeb web)
	{
		return GetWebLayoutsFolder(web) + "listform.aspx?PageType=";
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool IsSetupPathVersioned(string strSubdir)
	{
		if (string.IsNullOrEmpty(strSubdir))
		{
			throw new ArgumentNullException("strSubdir");
		}
		if (strSubdir.StartsWith("template\\", StringComparison.OrdinalIgnoreCase) && !strSubdir.StartsWith("template\\admin\\", StringComparison.OrdinalIgnoreCase) && !strSubdir.StartsWith("template\\sql\\", StringComparison.OrdinalIgnoreCase) && !strSubdir.StartsWith("template\\SiteTemplates\\CENTRALADMIN\\", StringComparison.OrdinalIgnoreCase))
		{
			return true;
		}
		return false;
	}

	/// <summary>Returns the full local path for the specified subdirectory.</summary>
	/// <returns>A string that contains the full local path. For example, C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\12\Lists and C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\12\Lists\Announcements.</returns>
	/// <param name="strSubdir">A string that contains the Web site-relative URL for the subdirectory. For example, Lists/Announcements.</param>
	[Obsolete("use GetVersionedGenericSetupPath to explicitly specify version")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static string GetGenericSetupPath(string strSubdir)
	{
		if (!string.IsNullOrEmpty(strSubdir) && IsSetupPathVersioned(strSubdir))
		{
			return GetVersionedGenericSetupPath(strSubdir, 14);
		}
		return GetVersionedGenericSetupPath(strSubdir, 0);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static string GetCurrentGenericSetupPath(string strSubdir)
	{
		if (string.IsNullOrEmpty(strSubdir) || IsSetupPathVersioned(strSubdir))
		{
			ULS.SendTraceTag(1667737u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "{0}", string.Format(CultureInfo.InvariantCulture, "calling GetCurrentGenericSetupPath for a versioned path: {0}", new object[1] { strSubdir }));
		}
		return GetVersionedGenericSetupPath(strSubdir, 0);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static string GetVersionedGenericSetupPath(string strSubdir, int desiredPathVersion)
	{
		if (desiredPathVersion == 0)
		{
			return GetGenericSetupPathNoFallback(strSubdir);
		}
		string genericSetupPathBase = GetGenericSetupPathBase();
		int setupPathNumberFromCompatibilityLevel = GetSetupPathNumberFromCompatibilityLevel((VcompatibilityLevel)desiredPathVersion);
		return genericSetupPathBase + setupPathNumberFromCompatibilityLevel.ToString(CultureInfo.InvariantCulture) + Path.DirectorySeparatorChar + strSubdir;
	}

	private static void InitGenericSetupPath()
	{
		if (!s_genericSetupPathInitialized)
		{
			string localMachineRegistryValue = SPUtilityInternal.GetLocalMachineRegistryValue(SPUtilityInternal.VKEY_FPSEVer, "Location");
			if (!string.IsNullOrEmpty(localMachineRegistryValue))
			{
				s_strRegLoc = ((localMachineRegistryValue[localMachineRegistryValue.Length - 1] == Path.DirectorySeparatorChar) ? localMachineRegistryValue : (localMachineRegistryValue + Path.DirectorySeparatorChar));
				int length = s_strRegLoc.Length;
				if (length >= 4 && char.IsDigit(s_strRegLoc[length - 2]) && char.IsDigit(s_strRegLoc[length - 3]) && Path.DirectorySeparatorChar == s_strRegLoc[length - 4])
				{
					s_genericSetupPathBase = s_strRegLoc.Substring(0, length - 3);
					s_genericSetupPathVersion = Convert.ToInt32(s_strRegLoc.Substring(length - 3, 2), CultureInfo.InvariantCulture);
					if (s_genericSetupPathVersion == 16)
					{
						s_genericSetupPathVersion = 15;
					}
				}
			}
		}
		s_genericSetupPathInitialized = true;
	}

	internal static string GetGenericSetupPathNoFallback(string relativePath)
	{
		InitGenericSetupPath();
		if (s_strRegLoc != null)
		{
			return s_strRegLoc + relativePath;
		}
		return null;
	}

	internal static string GetGenericSetupPathWithFallback(string absoluteOrRelativePath)
	{
		return GetGenericSetupPathWithFallback(absoluteOrRelativePath, 0);
	}

	internal static string GetGenericSetupPathWithFallback(string absoluteOrRelativePath, int desiredPathVersion)
	{
		int version;
		string preVersion;
		string postVersion;
		bool absolutePathExists;
		return GetGenericSetupPathWithFallback(absoluteOrRelativePath, desiredPathVersion, out version, out preVersion, out postVersion, out absolutePathExists);
	}

	internal static string GetGenericSetupPathRootWithFallback(string setupRelativePath)
	{
		return GetGenericSetupPathRootWithFallback(setupRelativePath, 0);
	}

	internal static string GetGenericSetupPathRootWithFallback(string setupRelativePath, int desiredPathVersion)
	{
		bool flag = Path.HasExtension(setupRelativePath);
		string genericSetupPathBase = GetGenericSetupPathBase();
		desiredPathVersion = GetSetupPathNumberFromCompatibilityLevel((VcompatibilityLevel)desiredPathVersion);
		int num = desiredPathVersion;
		int num2 = num;
		if (!string.IsNullOrEmpty(setupRelativePath))
		{
			while (num2 >= 12)
			{
				string path = genericSetupPathBase + num2.ToString(CultureInfo.InvariantCulture) + Path.DirectorySeparatorChar + setupRelativePath;
				new FileIOPermission(FileIOPermissionAccess.Read, path).Assert();
				try
				{
					if ((flag && System.IO.File.Exists(path)) || (!flag && Directory.Exists(path)))
					{
						num = num2;
						break;
					}
				}
				finally
				{
					CodeAccessPermission.RevertAssert();
				}
				num2--;
			}
		}
		return genericSetupPathBase + num.ToString(CultureInfo.InvariantCulture);
	}

	internal static string GetGenericSetupPathWithFallback(string absoluteOrRelativePath, out int version, out string preVersion, out string postVersion)
	{
		return GetGenericSetupPathWithFallback(absoluteOrRelativePath, 0, out version, out preVersion, out postVersion);
	}

	internal static string GetGenericSetupPathWithFallback(string absoluteOrRelativePath, int desiredPathVersion, out int version, out string preVersion, out string postVersion)
	{
		bool absolutePathExists;
		return GetGenericSetupPathWithFallback(absoluteOrRelativePath, desiredPathVersion, out version, out preVersion, out postVersion, out absolutePathExists);
	}

	internal static string GetGenericSetupPathWithFallback(string absoluteOrRelativePath, out int version, out string preVersion, out string postVersion, out bool absolutePathExists)
	{
		return GetGenericSetupPathWithFallback(absoluteOrRelativePath, 0, out version, out preVersion, out postVersion, out absolutePathExists);
	}

	internal static string GetGenericSetupPathWithFallback(string absoluteOrRelativePath, int desiredPathVersion, out int version, out string preVersion, out string postVersion, out bool absolutePathExists)
	{
		version = desiredPathVersion;
		preVersion = null;
		postVersion = null;
		absolutePathExists = false;
		if (string.IsNullOrEmpty(absoluteOrRelativePath))
		{
			return GetVersionedGenericSetupPath(absoluteOrRelativePath, desiredPathVersion);
		}
		if (absoluteOrRelativePath.Length >= 2 && absoluteOrRelativePath[0] == '\\' && absoluteOrRelativePath[1] != '\\')
		{
			absoluteOrRelativePath = absoluteOrRelativePath.Substring(1);
		}
		string text = null;
		string text2 = null;
		bool flag = Path.IsPathRooted(absoluteOrRelativePath);
		bool flag2 = Path.HasExtension(absoluteOrRelativePath);
		if (flag)
		{
			text = absoluteOrRelativePath;
		}
		else
		{
			text2 = absoluteOrRelativePath;
			text = GetVersionedGenericSetupPath(text2, desiredPathVersion);
		}
		if (string.IsNullOrEmpty(text))
		{
			absolutePathExists = true;
		}
		else
		{
			new FileIOPermission(FileIOPermissionAccess.Read, text).Assert();
			try
			{
				if ((flag2 && System.IO.File.Exists(text)) || (!flag2 && Directory.Exists(text)))
				{
					absolutePathExists = true;
				}
			}
			finally
			{
				CodeAccessPermission.RevertAssert();
			}
		}
		if (absolutePathExists)
		{
			return text;
		}
		if (flag)
		{
			string versionedGenericSetupPath = GetVersionedGenericSetupPath(string.Empty, 0);
			string versionedGenericSetupPath2 = GetVersionedGenericSetupPath(string.Empty, desiredPathVersion);
			if (text.StartsWith(versionedGenericSetupPath, StringComparison.OrdinalIgnoreCase))
			{
				text2 = text.Substring(versionedGenericSetupPath.Length);
			}
			else
			{
				if (!text.StartsWith(versionedGenericSetupPath2, StringComparison.OrdinalIgnoreCase))
				{
					return GetGenericSetupPathNoFallback(text);
				}
				text2 = text.Substring(versionedGenericSetupPath2.Length);
			}
		}
		if (text2 != null && text2.Length >= 1)
		{
			int num = desiredPathVersion;
			if (desiredPathVersion == 0)
			{
				num = GetGenericSetupPathVersion();
			}
			if (num > 15)
			{
				num = 15;
			}
			string genericSetupPathBase = GetGenericSetupPathBase();
			string text3 = Path.DirectorySeparatorChar + text2;
			string text4 = null;
			while (--num >= 12)
			{
				text4 = genericSetupPathBase + GetSetupPathNumberFromCompatibilityLevel((VcompatibilityLevel)num).ToString(CultureInfo.InvariantCulture) + text3;
				if ((flag2 && System.IO.File.Exists(text4)) || (!flag2 && Directory.Exists(text4)))
				{
					version = num;
					preVersion = genericSetupPathBase;
					postVersion = text3;
					absolutePathExists = true;
					return text4;
				}
			}
		}
		return text;
	}

	internal static string GetGenericSetupPathBase()
	{
		InitGenericSetupPath();
		return s_genericSetupPathBase;
	}

	internal static int GetGenericSetupPathVersion()
	{
		InitGenericSetupPath();
		return s_genericSetupPathVersion;
	}

	internal static string GetGenericSetupPath4(string strSubdir)
	{
		string genericSetupPathBase = GetGenericSetupPathBase();
		if (genericSetupPathBase != null)
		{
			return genericSetupPathBase + "14" + Path.DirectorySeparatorChar + strSubdir;
		}
		return null;
	}

	internal static string GetGenericSetupPath3(string strSubdir)
	{
		string genericSetupPathBase = GetGenericSetupPathBase();
		if (genericSetupPathBase != null)
		{
			return genericSetupPathBase + "12" + Path.DirectorySeparatorChar + strSubdir;
		}
		return null;
	}

	internal static string GetGenericSetupPath2(string strSubdir)
	{
		string genericSetupPathBase = GetGenericSetupPathBase();
		if (genericSetupPathBase != null)
		{
			return genericSetupPathBase + "60" + Path.DirectorySeparatorChar + strSubdir;
		}
		return null;
	}

	internal static string GetRootSetupPath(string strSubdir)
	{
		return SPAdministrationServiceUtilities.GetRootSetupPath(strSubdir);
	}

	internal static string GetRootSetupPath(string strSubdir, int desiredPathVersion)
	{
		string genericSetupPathBase = GetGenericSetupPathBase();
		if (genericSetupPathBase != null)
		{
			return genericSetupPathBase + desiredPathVersion.ToString(CultureInfo.InvariantCulture) + Path.DirectorySeparatorChar + strSubdir;
		}
		return null;
	}

	internal static string GetLayoutsSetupPath()
	{
		return GetVersionedGenericSetupPath("Template\\layouts", 0);
	}

	internal static string GetLayoutsSetupPath(int desiredPathVersion)
	{
		return GetVersionedGenericSetupPath("Template\\layouts", desiredPathVersion);
	}

	internal static string GetTemplatesSetupPath()
	{
		return GetVersionedGenericSetupPath("Template", 0);
	}

	internal static string GetTemplatesSetupPath(int desiredPathVersion)
	{
		return GetVersionedGenericSetupPath("Template", desiredPathVersion);
	}

	internal static string GetFeaturesSetupPath()
	{
		return GetVersionedGenericSetupPath("Template\\Features", 0);
	}

	internal static string GetFeaturesSetupPath(int desiredPathVersion)
	{
		return GetVersionedGenericSetupPath("Template\\Features", desiredPathVersion);
	}

	internal static string GetImagesSetupPath()
	{
		return GetVersionedGenericSetupPath("Template\\images", 0);
	}

	internal static string GetImagesSetupPath(int desiredPathVersion)
	{
		return GetVersionedGenericSetupPath("Template\\images", desiredPathVersion);
	}

	/// <param name="name"></param>
	/// <param name="localizable"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static string MakeBrowserCacheSafeLayoutsUrl(string name, bool localizable)
	{
		return MakeBrowserCacheSafeLayoutsUrl(name, null, localizable, 0);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal static string MakeBrowserCacheSafeLayoutsUrl(string name, string sideBySideToken, bool localizable)
	{
		return MakeBrowserCacheSafeLayoutsUrl(name, sideBySideToken, localizable, 0);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static string MakeBrowserCacheSafeLayoutsUrl(string name, bool localizable, int desiredVersion)
	{
		return MakeBrowserCacheSafeLayoutsUrl(name, null, localizable, desiredVersion);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal static string MakeBrowserCacheSafeLayoutsUrl(string name, string sideBySideToken, bool localizable, int desiredVersion)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		if (IsLayoutsUrl(name) || IsAxdReference(name))
		{
			return name;
		}
		int lcidUI = 0;
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		if (desiredVersion == 0)
		{
			desiredVersion = contextWeb?.Site.CompatibilityLevel ?? 15;
			ULS.SendTraceTag(2097671u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.Verbose, "desiredVersion: {0}", desiredVersion);
		}
		if (desiredVersion < 15)
		{
			sideBySideToken = null;
		}
		if (localizable)
		{
			lcidUI = Thread.CurrentThread.CurrentUICulture.LCID;
		}
		string text = desiredVersion + "/";
		string text2 = string.Empty;
		SPWebService contentService = SPWebService.ContentService;
		if (null != contentService)
		{
			text2 = contentService.ResourceTag.ToString(CultureInfo.InvariantCulture);
		}
		text = (string.IsNullOrEmpty(sideBySideToken) ? (text + text2 + "/") : (text + sideBySideToken + "/"));
		text = text + lcidUI.ToString(CultureInfo.InvariantCulture) + "/" + name;
		string text3 = s_layoutsFileHashCache[text];
		if (text3 == null)
		{
			string keyOrValueToEncode;
			try
			{
				if (localizable)
				{
					string filePathForLocalizedLayoutsUrl = GetFilePathForLocalizedLayoutsUrl(ref lcidUI, name, sideBySideToken, desiredVersion);
					if (lcidUI == 0)
					{
						localizable = false;
					}
					if (!IsPathSubsumed(filePathForLocalizedLayoutsUrl, GetTemplatesSetupPath(desiredVersion)))
					{
						throw new ArgumentException("name");
					}
					if (string.IsNullOrEmpty(sideBySideToken))
					{
						keyOrValueToEncode = ComputeFileHash(filePathForLocalizedLayoutsUrl);
					}
					else
					{
						if (!System.IO.File.Exists(filePathForLocalizedLayoutsUrl))
						{
							ULS.SendTraceTag(5017936u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "CannotMakeBrowserCacheSafeLayoutsUrl unknown resource: {0}", text);
						}
						keyOrValueToEncode = sideBySideToken;
					}
				}
				else if (name.IndexOf("/", 0, StringComparison.OrdinalIgnoreCase) == -1)
				{
					if (string.IsNullOrEmpty(sideBySideToken))
					{
						keyOrValueToEncode = ComputeFileHash(GetVersionedGenericSetupPath("Template\\layouts", desiredVersion) + "/" + name);
					}
					else
					{
						string path = GetVersionedGenericSetupPath("Template\\layouts", desiredVersion) + "/" + sideBySideToken + "/" + name;
						if (!System.IO.File.Exists(path))
						{
							ULS.SendTraceTag(5017937u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "CannotMakeBrowserCacheSafeLayoutsUrl unknown resource: {0}", text);
						}
						keyOrValueToEncode = sideBySideToken;
					}
				}
				else
				{
					string text4 = "/" + GetLayoutsFolder(desiredVersion);
					if (string.IsNullOrEmpty(sideBySideToken))
					{
						text4 = text4 + "/" + sideBySideToken;
					}
					text4 = text4 + "/" + name;
					string text5 = HttpContext.Current.Server.MapPath(text4);
					if (!IsPathSubsumed(text5, GetTemplatesSetupPath(desiredVersion)))
					{
						throw new ArgumentException("name");
					}
					if (string.IsNullOrEmpty(sideBySideToken))
					{
						keyOrValueToEncode = ComputeFileHash(text5);
					}
					else
					{
						if (!System.IO.File.Exists(text5))
						{
							ULS.SendTraceTag(5017938u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "CannotMakeBrowserCacheSafeLayoutsUrl unknown resource: {0}", text);
						}
						keyOrValueToEncode = sideBySideToken;
					}
				}
			}
			catch (NotSupportedException)
			{
				ULS.SendTraceTag(2097672u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.Unexpected, "CannotMakeBrowserCacheSafeLayoutsUrl NotSupportedException: {0}", text);
				s_layoutsFileHashCache[text] = string.Empty;
				throw new SPException(SPResource.GetString("CannotMakeBrowserCacheSafeLayoutsUrl", localizable ? text : name));
			}
			catch (IOException)
			{
				ULS.SendTraceTag(2097673u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.Unexpected, "CannotMakeBrowserCacheSafeLayoutsUrl IOException: {0}", text);
				s_layoutsFileHashCache[text] = string.Empty;
				throw new SPException(SPResource.GetString("CannotMakeBrowserCacheSafeLayoutsUrl", localizable ? text : name));
			}
			catch (ArgumentException)
			{
				ULS.SendTraceTag(4331615u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.Unexpected, "CannotMakeBrowserCacheSafeLayoutsUrl ArgumentException: {0}", text);
				s_layoutsFileHashCache[text] = string.Empty;
				throw new SPException(SPResource.GetString("CannotMakeBrowserCacheSafeLayoutsUrl", localizable ? text : name));
			}
			string text6 = MakeLayoutsUrlCore(contextWeb, name, sideBySideToken, webRelative: false, localizable, lcidUI, desiredVersion);
			text3 = text6;
			if (string.IsNullOrEmpty(sideBySideToken))
			{
				keyOrValueToEncode = SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode);
				text3 = text3 + "?rev=" + keyOrValueToEncode;
				if (!string.IsNullOrEmpty(text2))
				{
					text3 = text3 + "TAG" + text2;
				}
			}
			s_layoutsFileHashCache[text] = text3;
		}
		else if (text3.Length == 0)
		{
			SPQosFailureTagMonitor.AddQosFailureTag(2200540u);
			SPReliabilityMonitorBase.WriteFailureTag(8233937u, "This results in a page rendering improperly");
			ULS.SendTraceTag(2200540u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.Unexpected, "CannotMakeBrowserCacheSafeLayoutsUrl: {0}", text);
			throw new SPException(SPResource.GetString("CannotMakeBrowserCacheSafeLayoutsUrl", localizable ? text : name));
		}
		return text3;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool SendUpgradeAvailableNotification(SPSite site)
	{
		using SPSmtpClient sPSmtpClient = new SPSmtpClient(site);
		System.Net.Mail.MailMessage siteUpgradeAvailableMailMessage = MailMessages.GetSiteUpgradeAvailableMailMessage(site);
		return sPSmtpClient.TrySend(siteUpgradeAvailableMailMessage);
	}

	internal static VcompatibilityLevel GetCompatibilityLevelFromSetupPathVersion(VsetupPathVersion verSetupPath)
	{
		switch (verSetupPath)
		{
		case VsetupPathVersion.vspv2003:
			return VcompatibilityLevel.vcl2003;
		case VsetupPathVersion.vspv2007:
			return VcompatibilityLevel.vcl2007;
		case VsetupPathVersion.vspv2010:
			return VcompatibilityLevel.vcl2010;
		case VsetupPathVersion.vspv2013:
		case VsetupPathVersion.vspv2014:
			return VcompatibilityLevel.vcl2013;
		default:
			throw new ArgumentException(SPResource.GetString("ArgumentEnumUnsupportedValue", verSetupPath), "verSetupPath");
		}
	}

	internal static VsetupPathVersion GetSetupPathVersionFromCompatibilityLevel(VcompatibilityLevel verCompatLevel)
	{
		switch (verCompatLevel)
		{
		case VcompatibilityLevel.vcl2003:
			return VsetupPathVersion.vspv2003;
		case VcompatibilityLevel.vcl2007:
			return VsetupPathVersion.vspv2007;
		case VcompatibilityLevel.vcl2010_0:
		case VcompatibilityLevel.vcl2010:
			return VsetupPathVersion.vspv2010;
		case (VcompatibilityLevel)0:
		case VcompatibilityLevel.vcl2013:
			return VsetupPathVersion.vspv2014;
		default:
			throw new ArgumentException(SPResource.GetString("ArgumentEnumUnsupportedValue", verCompatLevel), "verCompatLevel");
		}
	}

	internal static int GetSetupPathNumberFromCompatibilityLevel(VcompatibilityLevel verCompatLevel)
	{
		switch (verCompatLevel)
		{
		case VcompatibilityLevel.vcl2003:
			return 60;
		case VcompatibilityLevel.vcl2007:
			return 12;
		case VcompatibilityLevel.vcl2010_0:
		case VcompatibilityLevel.vcl2010:
			return 14;
		case (VcompatibilityLevel)0:
		case VcompatibilityLevel.vcl2013:
			return 16;
		default:
			throw new ArgumentException(SPResource.GetString("ArgumentEnumUnsupportedValue", verCompatLevel), "verCompatLevel");
		}
	}

	public static bool IsLayoutsUri(Uri uriToCheck)
	{
		if (null == uriToCheck)
		{
			throw new ArgumentNullException("uriToCheck");
		}
		if (!uriToCheck.IsAbsoluteUri)
		{
			uriToCheck = new Uri(new Uri("http://localhost/"), uriToCheck);
		}
		bool result = false;
		string text = HttpUtility.UrlDecode(uriToCheck.AbsolutePath);
		if (0 < text.IndexOf(ConcatUrls("/", GetLayoutsFolder(15)), StringComparison.OrdinalIgnoreCase))
		{
			result = true;
		}
		else if (0 < text.IndexOf(ConcatUrls("/", GetLayoutsFolder(14)), StringComparison.OrdinalIgnoreCase))
		{
			result = true;
		}
		return result;
	}

	public static bool IsLayoutsItemUri(Uri uriToCheck, string itemLayoutsPath)
	{
		if (null == uriToCheck)
		{
			throw new ArgumentNullException("uriToCheck");
		}
		if (string.IsNullOrEmpty(itemLayoutsPath))
		{
			throw new ArgumentNullException("itemLayoutsPath");
		}
		if (!uriToCheck.IsAbsoluteUri)
		{
			uriToCheck = new Uri(new Uri("http://localhost/"), uriToCheck);
		}
		bool result = false;
		string text = HttpUtility.UrlDecode(uriToCheck.AbsolutePath);
		if (text.EndsWith(ConcatUrls("/", ConcatUrls(GetLayoutsFolder(15), itemLayoutsPath)), StringComparison.OrdinalIgnoreCase))
		{
			result = true;
		}
		else if (text.EndsWith(ConcatUrls("/", ConcatUrls(GetLayoutsFolder(14), itemLayoutsPath)), StringComparison.OrdinalIgnoreCase))
		{
			result = true;
		}
		return result;
	}

	[ClientCallable]
	internal static SPFile CreateWikiPageInContextWeb([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPWikiPageCreationInformation parameters)
	{
		if (parameters == null)
		{
			throw new ArgumentNullException("parameters");
		}
		if (string.IsNullOrEmpty(parameters.ServerRelativeUrl) || !parameters.ServerRelativeUrl.StartsWith("/", StringComparison.Ordinal))
		{
			throw GetStandardArgumentException("parameters.ServerRelativeUrl");
		}
		if (SPContext.Current == null || SPContext.Current.Web == null)
		{
			throw new InvalidOperationException();
		}
		SPWeb web = SPContext.Current.Web;
		string webRelativeUrlFromUrl = web.GetWebRelativeUrlFromUrl(parameters.ServerRelativeUrl);
		string containingList = web.Request.GetContainingList(web.Url, webRelativeUrlFromUrl, bFile: true, bIsDocLib: false);
		if (string.IsNullOrEmpty(containingList))
		{
			throw new SPException(SPResource.GetString("CannotFindListContainer", parameters.ServerRelativeUrl));
		}
		Guid uniqueID = new Guid(containingList);
		SPList sPList = web.Lists[uniqueID];
		sPList.CheckPermissions(SPBasePermissions.AddListItems);
		if (SPListTemplateType.WebPageLibrary != sPList.BaseTemplate)
		{
			throw new SPException(SPResource.GetString("OnlyInWikiLibraries"));
		}
		SPFile sPFile = CreateNewWikiPage(sPList, parameters.ServerRelativeUrl);
		SPListItem item = sPFile.Item;
		string text = parameters.WikiHtmlContent;
		if (text == null)
		{
			text = "";
		}
		item["WikiField"] = text;
		item.UpdateOverwriteVersion();
		if ((sPList.ForceCheckout || item.MissingRequiredFields) && !IsCheckedOut(item))
		{
			sPFile.CheckOut();
		}
		return sPFile;
	}

	internal static bool RenderDeltaInternal(HttpContext ctx)
	{
		if (ctx != null)
		{
			string text = ctx.Request.Headers["Pragma"];
			if (text != null && text.Contains("SharePointAjaxDelta="))
			{
				return true;
			}
			string text2 = ctx.Request.Headers["X-Sharepoint"];
			if (text2 != null && text2.Contains("SharePointAjaxDelta="))
			{
				return true;
			}
			if ("POST" == ctx.Request.HttpMethod)
			{
				string text3 = ctx.Request.Form["AjaxDelta"];
				if (!string.IsNullOrEmpty(text3))
				{
					return text3.Trim() == "1";
				}
				return false;
			}
		}
		return false;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static bool IsInitialContentForStartPage(HttpContext ctx, bool requireIsDelta)
	{
		if (ctx != null && !string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(ctx.Request, "isStartPlt1")))
		{
			if (requireIsDelta)
			{
				return RenderDeltaInternal(ctx);
			}
			return true;
		}
		return false;
	}

	internal static void SetBrowserCacheHeaders(HttpContext context)
	{
		if (context != null && context.Response != null)
		{
			HttpCachePolicy cache = context.Response.Cache;
			cache.SetCacheability(HttpCacheability.ServerAndPrivate);
			cache.SetLastModified(context.Timestamp);
			cache.SetExpires(context.Timestamp.AddDays(-15.0));
			cache.SetMaxAge(IsInitialContentForStartPage(HttpContext.Current, requireIsDelta: true) ? TimeSpan.FromSeconds(30.0) : TimeSpan.Zero);
			cache.SetOmitVaryStar(omit: true);
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool FIsFatalException(Exception e)
	{
		if (!FIsProcessCriticalException(e) && !(e is BadImageFormatException))
		{
			return e is MissingMethodException;
		}
		return true;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool FIsProcessCriticalException(Exception ex)
	{
		if (!(ex is AccessViolationException) && !(ex is AppDomainUnloadedException) && !(ex is OutOfMemoryException) && !(ex is StackOverflowException) && !(ex is SecurityException) && !(ex is SEHException))
		{
			return ex is ThreadAbortException;
		}
		return true;
	}

	public static long ConvertDateTimeToJavaScriptTimeStamp(DateTime dt)
	{
		DateTime value = new DateTime(1970, 1, 1, 0, 0, 0, 0, DateTimeKind.Utc);
		return (long)dt.ToUniversalTime().Subtract(value).TotalMilliseconds;
	}
}
