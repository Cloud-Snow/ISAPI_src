using System;
using System.Collections;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using System.Security.Policy;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Web;
using System.Web.Configuration;
using System.Web.Hosting;
using System.Web.Security;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using Microsoft.IdentityModel.Claims;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Administration.UserLicensing;
using Microsoft.SharePoint.AppManagement;
using Microsoft.SharePoint.AzureTelemetry;
using Microsoft.SharePoint.Client.Services;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Instrumentation.DataContract;
using Microsoft.SharePoint.Instrumentation.Utilities;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.ApplicationRuntime;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPRequestModule : IHttpModule
{
	private enum ClientSvcCallType
	{
		None,
		CSOM,
		REST
	}

	private enum PathIndex
	{
		Other,
		_vti_bin,
		aspnet_client,
		_root_metadata_v1_json,
		_metadata_v1_json,
		_layouts,
		_wpresources,
		wpresources,
		_vti_adm,
		_admin,
		_vti_test,
		_api
	}

	[Flags]
	internal enum ExclusionAttributes
	{
		VirtualDirectory = 1,
		Folder = 2,
		File = 4
	}

	private const string _pageHashCodeFieldName = "MSO_PageHashCode";

	private const string REMOTE_ADDR = "REMOTE_ADDR";

	private const string X_FORWARDED_FOR = "X-FORWARDED-FOR";

	private const string X_FD_CLIENTIP = "X-FD-CLIENTIP";

	private const string EnabledExceptionFlagFileName = "EnabledRecordingExceptions.ini";

	private const string TooManyExceptionsThresholdStr = "TooManyExceptionsThreshold";

	private const string FirstChanceExceptionSamplingIntervalStr = "FirstChanceExceptionSamplingInterval";

	private const string DISABLESETTINGBROWSERCACHEHEADERS = "DisableSettingBrowserCacheHeaders";

	private const string CACHEHEADERSSET = "CacheHeadersSet";

	private const string RequestHeadersAdded = "SPRequestHeadersAdded";

	private const string cookieTrue = "1";

	private const string signoutPath = "SignOut.aspx";

	private const string startPath = "start.aspx";

	private const string cobaltSvcPath = "/_vti_bin/cobalt.ashx";

	private const string cellStorageSvcPath = "/_vti_bin/cellstorage.svc";

	private const string cellStorageHttpsSvcPath = "/_vti_bin/cellstorage.https.svc";

	private const string bdcResolverPickerSvcPath = "/_vti_bin/BDCResolverPickerService.svc";

	private const string clientSvcPath = "/_vti_bin/client.svc";

	private const int ThrottleBackOffRangeStart = 120;

	private const int ThrottleBackOffRangeEnd = 240;

	private const string s_serviceFactoryPattern = "<%\\s*@\\s*ServiceHost\\s+[^%\\>]*Factory\\s*=\\s*\"(?<factorytype>[^%\\>\"]+)\"[^%\\>]*%>";

	private static volatile bool s_virtualServerDataInitialized;

	private static bool s_virtualPathProviderInitialized;

	private static bool s_UnhandledExceptionHandlerInitialized;

	private static bool s_UnobservedTaskExceptionInitialized;

	private static object s_virtualServerDataInitializedSyncObject = new object();

	private static Dictionary<string, ExclusionAttributes> s_excludedFileList;

	private static bool s_isAdminWebApp;

	private static string s_LoginUrl;

	private static readonly string _layoutsMobileDirectoryRegexPattern = "\\/" + SPUtility.GetLayoutsFolder(0) + "\\/(\\d+\\/)*mobile\\/";

	private static readonly Regex _layoutsMobileDirectoryRegex = new Regex(_layoutsMobileDirectoryRegexPattern, RegexOptions.IgnoreCase);

	private static string s_KeepSessionAuthenticatedCookieValue = "";

	private static Dictionary<string, bool> s_validEndpointsForApps;

	private static string s_SkipAuthKey = "SkipAuth";

	private static readonly string s_IsLayoutsVersionRedirectKey = "IsLayoutsVersionRedirect";

	internal static string IgnoreUserSettingsOutOfSync = "WSS_IgnoreUserSettingsOutOfSync";

	internal static string AllowFramingFlag = "AllowFraming";

	internal static string RequestIsThrottledFlag = "RequestIsThrottled";

	private static SPPerformanceInspector _PerformanceInspector;

	private static Guid _RequestManagementSettingsId;

	private static Guid _WebApplicationId;

	private static SPLongTickTimer s_ualTimeout = new SPLongTickTimer(new TimeSpan(0, 5, 0).Ticks);

	private static SPAgeOutCache<string, SPOneTimeUserLogger> s_ualLoggedUsers = new SPAgeOutCache<string, SPOneTimeUserLogger>(SPOneTimeUserLogger.Factory, s_ualTimeout, StringComparer.OrdinalIgnoreCase);

	private static bool s_isUalStarted = false;

	private static object s_ualStartLock = new object();

	private static bool s_isUalEnabled = true;

	private static SPHeaderManager s_headerManager = new SPHeaderManager();

	private static string[] s_AnonymousLayoutsDirectories;

	private static string[] s_AnonymousVtiBinDirectories;

	private bool _moduleIntanceInitialized;

	private LayoutsApplication _layoutsApp;

	private SoapApplication _soapApp;

	private AdminApplication _adminApp;

	private PathIndex RequestPathIndex;

	private SPRequestModuleData _SPRequestModuleData;

	private bool _exclusion;

	private string _newPath;

	private string _originalPath;

	private bool _originalPathRestored;

	private bool _isMobileRequest;

	private bool _isAnonymousStaticRequest;

	private bool _isRequestManagementRequest;

	private bool _isPingRequest;

	private IDisposable _aggregateResourceTally;

	private static ConcurrentDictionary<string, int> s_FirstChanceExceptionCount = new ConcurrentDictionary<string, int>();

	private int _firstChanceExceptionSamplingCount;

	private int c_TooManyExceptionsThreshold = 1000;

	private int c_FirstChanceExceptionSamplingInterval = 10;

	private static string[] s_PathsToRewrite = new string[11]
	{
		"/_vti_bin/", "/aspnet_client/", "/_layouts/15/metadata/json/1/rootcertificate", "/_layouts/15/metadata/json/1", "/_layouts/", "/_wpresources/", "/wpresources/", "/_vti_adm/", "/_admin/", "/_vti_test/",
		"/_api/"
	};

	private static string[] s_StaticExtensions = new string[8] { ".htm", ".htc", ".xml", ".cab", ".xap", ".svg", ".xsl", ".js" };

	private static int[] s_FilteredStatusCodes = new int[1] { 401 };

	private static string[] s_FilesIgnoreInThrottling = new string[1] { "erroricon.png" };

	internal static string[] s_shareByLinkLayoutsPages = new string[6]
	{
		"/_layouts/guestaccess.aspx",
		SPUtility.LAYOUTS_LATESTVERSION + "guestaccess.aspx",
		"/_layouts/download.aspx",
		SPUtility.LAYOUTS_LATESTVERSION + "download.aspx",
		"/_layouts/WopiFrame.aspx",
		SPUtility.LAYOUTS_LATESTVERSION + "WopiFrame.aspx"
	};

	internal static string[] s_AnonymousLayoutsDynamicPages = new string[6]
	{
		"/_layouts/jsonmetadata.ashx",
		SPUtility.LAYOUTS_LATESTVERSION + "jsonmetadata.ashx",
		SPUtility.LAYOUTS_LATESTVERSION + "defaultcss.ashx",
		"/_layouts/WopiFrame.aspx",
		SPUtility.LAYOUTS_LATESTVERSION + "WopiFrame.aspx",
		SPUtility.LAYOUTS_LATESTVERSION + "appwebproxy.aspx"
	};

	internal static string[] s_vtiBinAnonymousPages = new string[2] { "/_vti_bin/wopi.ashx/", "/_vti_bin/ExcelRest.aspx/" };

	private static Regex s_LayoutsAspxPageRegex = new Regex("/_layouts/(\\d{2}/)?(.+\\.aspx$)", RegexOptions.IgnoreCase | RegexOptions.Compiled);

	private string signoutPathRoot = "/_layouts/SignOut.aspx";

	private string signoutPathPrevious = "/" + SPUtility.GetLayoutsFolder(14) + "/SignOut.aspx";

	private string signoutPathCurrent = "/" + SPUtility.GetLayoutsFolder(15) + "/SignOut.aspx";

	private string startPathRoot = "/_layouts/start.aspx";

	private string startPathPrevious = "/" + SPUtility.GetLayoutsFolder(14) + "/start.aspx";

	private string startPathCurrent = "/" + SPUtility.GetLayoutsFolder(15) + "/start.aspx";

	[ThreadStatic]
	private static Random randomNumberGenerator;

	private static SPVolatileCache<string, bool> s_rewritePathInfoUsingAuthSchemeCache = new SPVolatileCache<string, bool>();

	private static int s_requestCount = 0;

	private bool EnabledRecordingFirstChanceException
	{
		get
		{
			bool result = false;
			string path = Path.Combine(SPAdministrationServiceUtilities.ConfigurationDirectoryPath, "EnabledRecordingExceptions.ini");
			try
			{
				if (File.Exists(path))
				{
					using (StreamReader streamReader = new StreamReader(path))
					{
						while (!streamReader.EndOfStream)
						{
							string text = streamReader.ReadLine().Trim();
							if (string.IsNullOrEmpty(text))
							{
								continue;
							}
							string[] array = text.Split("=".ToCharArray(), StringSplitOptions.RemoveEmptyEntries);
							if (array.Length == 2 && int.TryParse(array[1].Trim(), out var result2))
							{
								switch (array[0].Trim())
								{
								case "TooManyExceptionsThreshold":
									c_TooManyExceptionsThreshold = result2;
									break;
								case "FirstChanceExceptionSamplingInterval":
									c_FirstChanceExceptionSamplingInterval = result2;
									break;
								}
							}
						}
					}
					result = true;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7164056u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.High, "Cannot find flag file for recording exceptions due to {0}", ex);
			}
			return result;
		}
	}

	internal static string[] PathsToRewrite => s_PathsToRewrite;

	internal static SPPerformanceInspector PerformanceInspector => _PerformanceInspector;

	internal static int ContextCompatibilityLevel => GetContextCompatibilityLevel(SPAlternateUrl.ContextUri);

	private static bool InSharepointApplication => s_virtualPathProviderInitialized;

	private static Random RandomNumberGenerator => randomNumberGenerator ?? (randomNumberGenerator = new Random());

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	void IHttpModule.Init(HttpApplication app)
	{
		if (!(app is SPHttpApplication))
		{
			return;
		}
		if (!s_virtualPathProviderInitialized)
		{
			lock (s_virtualServerDataInitializedSyncObject)
			{
				if (!s_virtualPathProviderInitialized)
				{
					Dictionary<string, ExclusionAttributes> dictionary = new Dictionary<string, ExclusionAttributes>(StringComparer.OrdinalIgnoreCase);
					dictionary["/app_themes"] = ExclusionAttributes.Folder;
					dictionary["/app_browsers"] = ExclusionAttributes.Folder;
					dictionary["/defaultwsdlhelpgenerator.aspx"] = ExclusionAttributes.File;
					dictionary["/clientaccesspolicy.xml"] = ExclusionAttributes.File;
					dictionary["/crossdomain.xml"] = ExclusionAttributes.File;
					VirtualPathProvider virtualPathProvider = HostingEnvironment.VirtualPathProvider;
					if (virtualPathProvider != null && virtualPathProvider.DirectoryExists("/"))
					{
						VirtualDirectory directory = virtualPathProvider.GetDirectory("/");
						if (directory != null)
						{
							IEnumerable children = directory.Children;
							if (children != null)
							{
								foreach (VirtualFileBase item in children)
								{
									string virtualPath = item.VirtualPath;
									virtualPath = virtualPath.TrimEnd('/');
									ExclusionAttributes exclusionAttributes = (ExclusionAttributes)0;
									exclusionAttributes = ((!item.IsDirectory) ? (exclusionAttributes | ExclusionAttributes.File) : (exclusionAttributes | ExclusionAttributes.Folder));
									dictionary[virtualPath] = exclusionAttributes;
								}
							}
						}
					}
					s_excludedFileList = dictionary;
					SPVirtualPathProvider virtualPathProvider2 = new SPVirtualPathProvider();
					HostingEnvironment.RegisterVirtualPathProvider(virtualPathProvider2);
					s_virtualPathProviderInitialized = true;
				}
				SPTemplateFileSystemWatcher.Local.Initialize();
				_ = SPPerformanceCounterAgent.Current;
				SPAudit.Initialize();
			}
		}
		if (!SPGlobal.IsSPO)
		{
			ULS.SendTraceTag(7376929u, ULSCat.msoulscat_WSS_Health, ULSTraceLevel.Verbose, "[Azure Telemetry] On-prem - NOT enabled.");
			app.BeginRequest += BeginRequestHandler;
			app.PostAuthenticateRequest += PostAuthenticateRequestHandler;
			app.PostAuthorizeRequest += PostAuthorizeRequestHandler;
			app.PostResolveRequestCache += PostResolveRequestCacheHandler;
			app.AcquireRequestState += AcquireRequestStateHandler;
			app.PostAcquireRequestState += PostAcquireRequestStateHandler;
			app.PreRequestHandlerExecute += PreRequestExecuteAppHandler;
			app.PreSendRequestHeaders += PreSendRequestHeaders;
			app.Error += ErrorAppHandler;
			app.PostLogRequest += PostLogRequestHandler;
			app.EndRequest += EndRequestHandler;
		}
		else
		{
			ULS.SendTraceTag(7376930u, ULSCat.msoulscat_WSS_Health, ULSTraceLevel.Verbose, "[Azure Telemetry] SPO - enabled.");
			app.BeginRequest += SPAzureTelemetryMonitoredScope.WrapEventHandler("Microsoft_FileServices", "SPO-SPRequestModule", "Http.BeginRequestHandler", BeginRequestHandler);
			app.PostAuthenticateRequest += SPAzureTelemetryMonitoredScope.WrapEventHandler("Microsoft_FileServices", "SPO-SPRequestModule", "Http.PostAuthenticateRequestHandler", PostAuthenticateRequestHandler);
			app.PostAuthorizeRequest += SPAzureTelemetryMonitoredScope.WrapEventHandler("Microsoft_FileServices", "SPO-SPRequestModule", "Http.PostAuthorizeRequestHandler", PostAuthorizeRequestHandler);
			app.PostResolveRequestCache += SPAzureTelemetryMonitoredScope.WrapEventHandler("Microsoft_FileServices", "SPO-SPRequestModule", "Http.PostResolveRequestCacheHandler", PostResolveRequestCacheHandler);
			app.AcquireRequestState += SPAzureTelemetryMonitoredScope.WrapEventHandler("Microsoft_FileServices", "SPO-SPRequestModule", "Http.AcquireRequestStateHandler", AcquireRequestStateHandler);
			app.PostAcquireRequestState += SPAzureTelemetryMonitoredScope.WrapEventHandler("Microsoft_FileServices", "SPO-SPRequestModule", "Http.PostAcquireRequestStateHandler", PostAcquireRequestStateHandler);
			app.PreRequestHandlerExecute += SPAzureTelemetryMonitoredScope.WrapEventHandler("Microsoft_FileServices", "SPO-SPRequestModule", "Http.PreRequestExecuteAppHandler", PreRequestExecuteAppHandler);
			app.PreSendRequestHeaders += SPAzureTelemetryMonitoredScope.WrapEventHandler("Microsoft_FileServices", "SPO-SPRequestModule", "Http.PreSendRequestHeaders", PreSendRequestHeaders);
			app.Error += SPAzureTelemetryMonitoredScope.WrapEventHandler("Microsoft_FileServices", "SPO-SPRequestModule", "Http.ErrorAppHandler", ErrorAppHandler);
			app.PostLogRequest += SPAzureTelemetryMonitoredScope.WrapEventHandler("Microsoft_FileServices", "SPO-SPRequestModule", "Http.PostLogRequestHandler", PostLogRequestHandler);
			app.EndRequest += SPAzureTelemetryMonitoredScope.WrapEventHandler("Microsoft_FileServices", "SPO-SPRequestModule", "Http.EndRequestHandler", EndRequestHandler);
		}
		ULS.SendTraceTag(5306048u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.High, "Initialized http module in app domain {0} ({1})", AppDomain.CurrentDomain.FriendlyName, AppDomain.CurrentDomain.Id);
	}

	private void EnsureInitialize()
	{
		if (!s_UnhandledExceptionHandlerInitialized)
		{
			lock (s_virtualServerDataInitializedSyncObject)
			{
				if (!s_UnhandledExceptionHandlerInitialized)
				{
					AppDomain currentDomain = AppDomain.CurrentDomain;
					if (currentDomain != null)
					{
						currentDomain.UnhandledException += UnhandledExceptionHandler;
						s_UnhandledExceptionHandlerInitialized = true;
						if (EnabledRecordingFirstChanceException)
						{
							currentDomain.FirstChanceException += FirstChanceExceptionHandler;
						}
					}
				}
			}
		}
		if (!s_UnobservedTaskExceptionInitialized)
		{
			lock (s_virtualServerDataInitializedSyncObject)
			{
				if (!s_UnobservedTaskExceptionInitialized)
				{
					TaskScheduler.UnobservedTaskException += UnobservedTaskExceptionHandler;
					s_UnobservedTaskExceptionInitialized = true;
				}
			}
		}
		if (!s_virtualServerDataInitialized)
		{
			lock (s_virtualServerDataInitializedSyncObject)
			{
				if (!s_virtualServerDataInitialized)
				{
					SPWebApplication sPWebApplication = null;
					if (!SPFarm.Joined || !(null != SPFarm.Local))
					{
						throw new WebPartPageUserException(SPResource.GetString("NoConfigurationDatabaseFound"));
					}
					sPWebApplication = SPWebApplication.Lookup(SPFarm.Local, SPAlternateUrl.ContextUri, fallbackToHttpContext: true, out var _, out var _, out var _);
					if (null != sPWebApplication)
					{
						_WebApplicationId = sPWebApplication.Id;
						s_LoginUrl = FormsAuthentication.LoginUrl;
						s_KeepSessionAuthenticatedCookieValue = sPWebApplication.Id.ToString("B");
						if (sPWebApplication is SPAdministrationWebApplication)
						{
							s_isAdminWebApp = true;
						}
						else
						{
							SPSecurity.s_AdministrationAllowedInCurrentProcess = !sPWebApplication.WebService.RemoteAdministratorAccessDenied;
							_PerformanceInspector = SPPerformanceInspector.GetInspector(sPWebApplication);
							if (sPWebApplication.RequestManagementSettings == null)
							{
								ULS.SendTraceTag(106527u, ULSCat.msoulscat_WSS_RequestManagement, ULSTraceLevel.Unexpected, "[SPRequestManagement] RequestManagementSettings was not found for application '{0}'", sPWebApplication.Name);
							}
							else
							{
								ULS.SendTraceTag(106528u, ULSCat.msoulscat_WSS_RequestManagement, ULSTraceLevel.Verbose, "[SPRequestManagement] RequestManagementSettings was found for application '{0}'", sPWebApplication.Name);
								_RequestManagementSettingsId = sPWebApplication.RequestManagementSettings.Id;
							}
						}
					}
					int num = SPProvisioningAssistant.s_AnonymousVtiBinDirectorySettings.Length;
					s_AnonymousVtiBinDirectories = new string[num];
					for (int i = 0; i < num; i++)
					{
						s_AnonymousVtiBinDirectories[i] = SPProvisioningAssistant.s_AnonymousVtiBinDirectorySettings[i].RequestPath;
					}
					num = SPProvisioningAssistant.s_AnonymousLayoutsDirectorySettings.Length;
					s_AnonymousLayoutsDirectories = new string[num];
					for (int j = 0; j < num; j++)
					{
						s_AnonymousLayoutsDirectories[j] = SPProvisioningAssistant.s_AnonymousLayoutsDirectorySettings[j].RequestPath;
					}
					s_virtualServerDataInitialized = true;
				}
			}
		}
		if (s_virtualServerDataInitialized && !_moduleIntanceInitialized)
		{
			_layoutsApp = new LayoutsApplication();
			_soapApp = new SoapApplication();
			if (s_isAdminWebApp)
			{
				_adminApp = new AdminApplication();
			}
			try
			{
				SQM.DpIncrementOne(SQMDP.DATAID_SERVERAPPLICATIONCOUNT);
				SQM.SetDpBitsOr(SQMDP.DATAID_SERVERAPPLICATION, 1u);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(946303600u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "{0}", ex.Message);
			}
			_moduleIntanceInitialized = true;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	void IHttpModule.Dispose()
	{
	}

	internal static bool IsExcludedPath(string virtualPath)
	{
		bool result = false;
		if (virtualPath == null || virtualPath.StartsWith("~/"))
		{
			throw new ArgumentException("virtualPath");
		}
		virtualPath += '/';
		virtualPath = virtualPath.Substring(0, virtualPath.IndexOf('/', 1));
		if (s_excludedFileList == null || s_excludedFileList.ContainsKey(virtualPath))
		{
			result = true;
		}
		return result;
	}

	internal static bool IsUntrustedLayoutsPath(string virtualPath)
	{
		if (!IsExcludedPath(virtualPath))
		{
			return false;
		}
		if (System.Web.HttpContext.Current != null && System.Web.HttpContext.Current.Items["PageControlAddUntrusted"] == null)
		{
			return false;
		}
		if (string.Compare(virtualPath, "/_layouts/sharedwfform.aspx", StringComparison.OrdinalIgnoreCase) == 0)
		{
			return true;
		}
		return false;
	}

	private void PreRequestExecuteAppHandler(object oSender, EventArgs ea)
	{
		ULS.SendTraceTag(5595604u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.PreRequestExecuteAppHandler Begin");
		if (_isAnonymousStaticRequest)
		{
			ULS.SendTraceTag(2470539u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.PreRequestExecuteAppHandler End");
			return;
		}
		System.Web.HttpContext httpContext = ((!(oSender is HttpApplication httpApplication)) ? null : httpApplication.Context);
		if (RequestPathIndex == PathIndex._layouts)
		{
			_layoutsApp.Application_PreRequestHandlerExecute(oSender, ea);
		}
		else if (s_isAdminWebApp && RequestPathIndex == PathIndex._admin)
		{
			_adminApp.Application_PreRequestHandlerExecute(oSender, ea);
		}
		else if (httpContext != null && httpContext.Request.ServerVariables["USE_ISAPI_MODULE"] == "1")
		{
			bool invalidUnicode = false;
			string encodedUrl = SPHttpUtility.UrlPathEncode(httpContext.Request.RawUrl, allowHashParameter: true, encodeUnicodeCharacters: true, ref invalidUnicode);
			s_headerManager.AddIsapiHeaders(httpContext, encodedUrl, httpContext.Request.Headers);
		}
		if (httpContext != null)
		{
			SPAggregateResourceTallyHelper.Send429ThrottledHttpResponseOnResourceBudgetExceededException(delegate
			{
				SPAggregateResourceTally.CheckCurrent(SPResourceKind.FrontEndCPU, 0);
			}, httpContext);
			if (SPAnonymousResourceTallyCache.IsRequestValidForThrottling(httpContext))
			{
				SPAggregateResourceTallyHelper.Send429ThrottledHttpResponseOnResourceBudgetExceededException(delegate
				{
					SPAggregateResourceTally.CheckCurrent(SPResourceKind.AnonymousPageViews, 0);
				}, httpContext);
			}
		}
		ULS.SendTraceTag(5595605u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.PreRequestExecuteAppHandler End");
	}

	private void ErrorAppHandler(object oSender, EventArgs ea)
	{
		ULS.SendTraceTag(5595606u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.ErrorAppHandler Begin");
		if (_isAnonymousStaticRequest || !(oSender is HttpApplication { Context: { Error: { } ex } context } httpApplication))
		{
			return;
		}
		if (IsCsomRestRequest(context) && DarkDeploymentUtility.IsFeatureEnabled(ExpFeatureId.ULSRunTimeTraceCacheCsomRest, null, null) && SPUtility.CheckTraceCacheFilter())
		{
			ULS.MarkNeedFlushTraceCacheOnError();
		}
		Exception ex2 = ex;
		context.Items["HttpHandlerException"] = "1";
		while (ex.InnerException != null)
		{
			ex = ex.InnerException;
		}
		if (ex is UnauthorizedAccessException && (!(context.Handler is Page page) || ScriptManager.GetCurrent(page) == null || !ScriptManager.GetCurrent(page).IsInAsyncPostBack))
		{
			ULS.SendTraceTag(1112286u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "UnauthorizedAccessException for the request. 403 Forbidden will be returned. Error={0}", ex2.Message + ex2.StackTrace);
			SPUtilityInternal.Send403(context);
		}
		ULS.SendTraceTag(946758497u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Application error when access {0}, Error={1}", context.Request.FilePath, ex.Message + ex.StackTrace);
		if (ex is ViewStateException)
		{
			string text = "SPRequestModule encountered a ViewStateException";
			ULS.SendExceptionTag(7635712u, ULSCat.msoulscat_WSS_General, ex, text);
			SPReliabilityMonitorBase.WriteFailureTag(7635713u, text, null, default(Guid), SPLogType.Diagnostic);
		}
		bool errorIsOnErrorPage = false;
		if (RequestPathIndex == PathIndex._layouts)
		{
			System.Web.HttpRequest request = context.Request;
			if (request != null && request.CurrentExecutionFilePath != null)
			{
				string str = request.CurrentExecutionFilePath.ToUpperInvariant();
				if (SPUtilityInternal.StsBinaryCompareIndexOf(str, "ERROR.ASPX") != -1)
				{
					errorIsOnErrorPage = true;
				}
				if (SPThreadContext.Items["PageNeedsHighReliability"] is string)
				{
					if (!(SPThreadContext.Items["RecoverFromMasterPageErrors"] is string text3))
					{
						try
						{
							SPThreadContext.Items["RecoverFromMasterPageErrors"] = "true";
							SPWeb contextWeb = SPControl.GetContextWeb(context);
							if (contextWeb != null)
							{
								SPWebPartManager webPartManager = contextWeb.WebPartManager;
								if (webPartManager != null)
								{
									webPartManager.Dispose();
									contextWeb.WebPartManager = null;
								}
							}
							httpApplication.Response.Clear();
							httpApplication.Server.ClearError();
							httpApplication.Server.Transfer(request.CurrentExecutionFilePath, preserveForm: true);
							return;
						}
						catch
						{
							SPThreadContext.Items["RecoverFromMasterPageErrors"] = null;
							SPThreadContext.Items["Recover_ErrorMessage"] = ex;
						}
					}
					else if (text3 == "false")
					{
						SPThreadContext.Items["RecoverFromMasterPageErrors"] = null;
					}
					SPThreadContext.Items["PageNeedsHighReliability"] = null;
				}
			}
		}
		if (IsCsomRestRequest(context))
		{
			SoapApplication.HandleError(httpApplication, tryUseRedirect: false);
		}
		else if (!_exclusion || RequestPathIndex == PathIndex._layouts || (s_isAdminWebApp && RequestPathIndex == PathIndex._admin))
		{
			ErrorHandler(httpApplication, errorIsOnErrorPage);
		}
		else if (RequestPathIndex == PathIndex._vti_bin || (s_isAdminWebApp && RequestPathIndex == PathIndex._vti_adm && _soapApp != null))
		{
			_soapApp.Application_Error(httpApplication);
		}
		ULS.SendTraceTag(5595607u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.ErrorAppHandler End");
	}

	internal static bool IsCsomRestRequest(System.Web.HttpContext context)
	{
		if (context != null && context.Request != null && context.Request.FilePath != null)
		{
			if (context.Request.FilePath.IndexOf("/_vti_bin/client.svc", StringComparison.OrdinalIgnoreCase) < 0)
			{
				return context.Request.FilePath.IndexOf("/_api", StringComparison.OrdinalIgnoreCase) >= 0;
			}
			return true;
		}
		return false;
	}

	private static ClientSvcCallType DetermineClientSvcCallType(System.Web.HttpContext context)
	{
		if (IsCsomRestRequest(context))
		{
			if (context.Request.Path.IndexOf("/ProcessQuery", StringComparison.OrdinalIgnoreCase) >= 0 && SPUtility.StsCompareStrings(context.Request.RequestType, "POST"))
			{
				return ClientSvcCallType.CSOM;
			}
			return ClientSvcCallType.REST;
		}
		return ClientSvcCallType.None;
	}

	internal void RewriteAndStorePath(System.Web.HttpContext context, string newFilePath)
	{
		_originalPath = context.Request.FilePath;
		_newPath = newFilePath;
		RewritePath(context, newFilePath);
		try
		{
			if (context.GetSection("system.web/httpRuntime") is HttpRuntimeSection httpRuntimeSection)
			{
				context.Server.ScriptTimeout = (int)httpRuntimeSection.ExecutionTimeout.TotalSeconds;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(960000630u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Unexpected, "Application error when reset script timeout for {0}, Error={1}", newFilePath, ex.ToString());
		}
	}

	private static void RewritePath(System.Web.HttpContext context, string newFilePath)
	{
		string pathInfo = context.Request.PathInfo;
		string queryString = context.Request.ServerVariables["QUERY_STRING"];
		if (newFilePath.EndsWith("shtml.dll", ignoreCase: true, CultureInfo.InvariantCulture) && !string.IsNullOrEmpty(pathInfo))
		{
			context.RewritePath(newFilePath + pathInfo, rebaseClientPath: true);
		}
		else
		{
			context.RewritePath(newFilePath, pathInfo, queryString, setClientFilePath: true);
		}
	}

	private bool IsAnonymousVtiBinRequest(string path)
	{
		if (RequestPathIndex != PathIndex._vti_bin)
		{
			return false;
		}
		string[] s_AnonymousVtiBinRequests = SPProvisioningAssistant.s_AnonymousVtiBinRequests;
		foreach (string value in s_AnonymousVtiBinRequests)
		{
			if (path.StartsWith(value, StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
		}
		string[] array = s_AnonymousVtiBinDirectories;
		foreach (string value2 in array)
		{
			if (path.StartsWith(value2, StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
		}
		return false;
	}

	internal static int GetContextCompatibilityLevel(Uri requestUri)
	{
		int result = 15;
		try
		{
			if (requestUri == null)
			{
				return result;
			}
			string appHostHeaderRedirectDomain = null;
			string appSiteDomainPrefix = null;
			string subscriptionName = null;
			string appSiteDomainId = null;
			SPSite.LookupSiteInfo(SPFarm.Local, contextSite: true, swapSchemeForPathBasedSites: false, ref requestUri, out var _, out var _, out var _, out var siteId, out var _, out var _, out var _, out var _, out var _, out appHostHeaderRedirectDomain, out appSiteDomainPrefix, out subscriptionName, out appSiteDomainId, out var _);
			SPSiteLookupInfo sPSiteLookupInfo = SPSiteCache.LookupById(siteId, SPFarm.Local);
			if (sPSiteLookupInfo == null)
			{
				return result;
			}
			SPSiteCollectionPropertyCache cache = ((ISPSiteLookupInfo)sPSiteLookupInfo).Cache;
			object obj = cache["compatibilityLevel"];
			if (obj != null)
			{
				result = (int)obj;
			}
			else
			{
				using SPSite sPSite = new SPSite(SPFarm.Local, SPAlternateUrl.ContextUri, contextSite: false);
				result = sPSite.CompatibilityLevel;
			}
		}
		catch (Exception ex)
		{
			if (InSharepointApplication)
			{
				ULS.SendTraceTag(1112285u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.High, "Exception trying get context compatibility level: {0}", ex.ToString());
			}
		}
		return result;
	}

	internal static Guid GetRequestSiteSubscriptionId(Uri requestUri)
	{
		if (SPFarm.CheckFlag(ServerDebugFlags.DisableSSIDResolutionInPostAuth))
		{
			return Guid.Empty;
		}
		Guid result = Guid.Empty;
		try
		{
			if (requestUri != null)
			{
				string appHostHeaderRedirectDomain = null;
				string appSiteDomainPrefix = null;
				string subscriptionName = null;
				string appSiteDomainId = null;
				SPSite.LookupSiteInfo(SPFarm.Local, contextSite: true, swapSchemeForPathBasedSites: false, ref requestUri, out var _, out var _, out var _, out var _, out var siteSubscriptionId, out var _, out var _, out var _, out var _, out appHostHeaderRedirectDomain, out appSiteDomainPrefix, out subscriptionName, out appSiteDomainId, out var _);
				result = siteSubscriptionId;
			}
		}
		catch (Exception ex)
		{
			if (InSharepointApplication)
			{
				ULS.SendTraceTag(8226188u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.High, "Exception trying get fetch site subscription id: {0}", ex.ToString());
			}
		}
		return result;
	}

	private static void RedirectForLayoutsPage(System.Web.HttpContext context)
	{
		System.Web.HttpRequest request = context.Request;
		string filePath = request.FilePath;
		if (string.Compare(request.HttpMethod, "POST", StringComparison.OrdinalIgnoreCase) == 0)
		{
			return;
		}
		Match match = s_LayoutsAspxPageRegex.Match(filePath);
		if (match == null || !match.Success || match.Groups.Count < 3)
		{
			return;
		}
		int contextCompatibilityLevel = ContextCompatibilityLevel;
		string text = string.Empty;
		if (contextCompatibilityLevel != 14)
		{
			text = contextCompatibilityLevel.ToString(CultureInfo.InvariantCulture) + "/";
		}
		int num = 14;
		string value = match.Groups[1].Value;
		if (!string.IsNullOrEmpty(value))
		{
			num = int.Parse(value.Substring(0, value.Length - 1), CultureInfo.InvariantCulture);
		}
		string text2 = string.Empty;
		if (num == contextCompatibilityLevel)
		{
			if (File.Exists(HostingEnvironment.MapPath(match.Groups[0].Value)))
			{
				return;
			}
			text2 = SPWacOldLinksManager.FindRedirectUrl(SPAlternateUrl.ContextUri);
			if (string.IsNullOrEmpty(text2))
			{
				return;
			}
		}
		string rawUrl = request.RawUrl;
		if (!rawUrl.StartsWith(filePath, StringComparison.OrdinalIgnoreCase))
		{
			return;
		}
		if (string.IsNullOrEmpty(text2))
		{
			string text3 = s_LayoutsAspxPageRegex.Replace(filePath, "/_layouts/" + text + "$2");
			string text4 = text3.Substring(SPUtilityInternal.StsBinaryCompareIndexOf(text3, "/_layouts/"));
			if (num < contextCompatibilityLevel && !File.Exists(HostingEnvironment.MapPath(text4)))
			{
				text2 = SPWacOldLinksManager.FindRedirectUrl(SPAlternateUrl.ContextUri);
				if (string.IsNullOrEmpty(text2))
				{
					ULS.SendTraceTag(800406u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "redirect cancelled. New VirtualPath doesn't exist: {0}", text4);
					return;
				}
			}
			else
			{
				text2 = text3 + rawUrl.Substring(filePath.Length);
			}
		}
		ULS.SendTraceTag(800407u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "redirecting {0} to {1}", rawUrl, text2);
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthZenMarkRequestAsLayoutsVersionRedirect))
		{
			MarkRequestAsLayoutsVersionRedirect();
		}
		SPUtility.Redirect(text2, SPRedirectFlags.Static, context);
	}

	private static bool IsAnonymousStaticRequest(string requestVirtualPath)
	{
		if (requestVirtualPath.StartsWith("/_layouts/", StringComparison.OrdinalIgnoreCase))
		{
			string[] array = s_AnonymousLayoutsDirectories;
			foreach (string value in array)
			{
				if (requestVirtualPath.StartsWith(value, StringComparison.OrdinalIgnoreCase))
				{
					return true;
				}
			}
			string[] s_AnonymousLayoutsRequests = SPProvisioningAssistant.s_AnonymousLayoutsRequests;
			foreach (string value2 in s_AnonymousLayoutsRequests)
			{
				if (requestVirtualPath.StartsWith(value2, StringComparison.OrdinalIgnoreCase))
				{
					return true;
				}
			}
			if (requestVirtualPath.EndsWith(".js", StringComparison.OrdinalIgnoreCase) || (DarkDeploymentUtility.IsFeatureEnabled(ExpFeatureId.SideBySideAuthFix, null, null) && requestVirtualPath.EndsWith(".css", StringComparison.OrdinalIgnoreCase)) || LayoutsApplication.IsLcidPath(requestVirtualPath))
			{
				return true;
			}
		}
		else
		{
			string[] s_AnonymousRootRequests = SPProvisioningAssistant.s_AnonymousRootRequests;
			foreach (string value3 in s_AnonymousRootRequests)
			{
				if (requestVirtualPath.StartsWith(value3, StringComparison.OrdinalIgnoreCase))
				{
					return true;
				}
			}
		}
		return false;
	}

	private bool IsAnonymousDynamicRequest(System.Web.HttpContext context)
	{
		if (RequestPathIndex != PathIndex._layouts)
		{
			return false;
		}
		string path = context.Request.Path;
		string[] array = s_AnonymousLayoutsDynamicPages;
		foreach (string value in array)
		{
			if (path.StartsWith(value, StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
		}
		return false;
	}

	private bool IsShareByLinkPage(System.Web.HttpContext context)
	{
		if (RequestPathIndex != PathIndex._layouts)
		{
			return false;
		}
		string path = context.Request.Path;
		string[] array = s_shareByLinkLayoutsPages;
		foreach (string value in array)
		{
			if (path.StartsWith(value, StringComparison.OrdinalIgnoreCase))
			{
				using (SPShareByLinkHandler sPShareByLinkHandler = new SPShareByLinkHandler(context))
				{
					return sPShareByLinkHandler.IsShareByLinkRequest;
				}
			}
		}
		return false;
	}

	private bool IsAnonymousVtiBinPage(System.Web.HttpContext context)
	{
		if (RequestPathIndex != PathIndex._vti_bin)
		{
			return false;
		}
		string path = context.Request.Path;
		string[] array = s_vtiBinAnonymousPages;
		foreach (string value in array)
		{
			if (path.StartsWith(value, StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
		}
		return false;
	}

	private static bool ShouldSkipAuth(string path)
	{
		if (CultureInfo.InvariantCulture.CompareInfo.IndexOf(path, "sharedaccess.asmx", CompareOptions.OrdinalIgnoreCase) > -1)
		{
			if (System.Web.HttpContext.Current != null)
			{
				System.Web.HttpContext.Current.Items[s_SkipAuthKey] = true;
			}
			return true;
		}
		return false;
	}

	public static bool SkipAuthForThisRequest()
	{
		bool result = false;
		if (System.Web.HttpContext.Current != null && System.Web.HttpContext.Current.Items.Contains(s_SkipAuthKey))
		{
			result = (bool)System.Web.HttpContext.Current.Items[s_SkipAuthKey];
		}
		return result;
	}

	private static void MarkRequestAsLayoutsVersionRedirect()
	{
		try
		{
			if (System.Web.HttpContext.Current != null && System.Web.HttpContext.Current.Items != null)
			{
				System.Web.HttpContext.Current.Items[s_IsLayoutsVersionRedirectKey] = true;
				ULS.SendTraceTag(8263497u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Verbose, "Successfully marked request as layouts version redirect.");
			}
			else
			{
				ULS.SendTraceTag(8263498u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Unexpected, "Tried to mark request as layouts version redirect but HttpContext is missing or corrupt.");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8263499u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Unexpected, "Tried to set that this is a layouts version redirect but got exception. Exception: '{0}'.", ex);
		}
	}

	public static bool IsLayoutsVersionRedirect()
	{
		bool flag = false;
		try
		{
			if (System.Web.HttpContext.Current != null && System.Web.HttpContext.Current.Items != null && System.Web.HttpContext.Current.Items.Contains(s_IsLayoutsVersionRedirectKey))
			{
				flag = (bool)System.Web.HttpContext.Current.Items[s_IsLayoutsVersionRedirectKey];
				ULS.SendTraceTag(8263500u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.VerboseEx, "Successfully got if this is a layouts version redirect. Value: '{0}'.", flag);
			}
			else
			{
				ULS.SendTraceTag(8263501u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Unexpected, "Tried to check that this is a layouts version redirect but HttpContext is missing or corrupt.");
				flag = false;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8263502u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Unexpected, "Tried to check that this is a layouts version redirect but got exception. Exception: '{0}'.", ex);
			flag = false;
		}
		return flag;
	}

	private static bool IsStaticPageRequest(string requestVirtualPath)
	{
		if (IsAnonymousStaticRequest(requestVirtualPath))
		{
			return true;
		}
		if (requestVirtualPath.StartsWith("/_layouts/", StringComparison.OrdinalIgnoreCase))
		{
			string[] array = s_StaticExtensions;
			foreach (string value in array)
			{
				if (requestVirtualPath.EndsWith(value, StringComparison.OrdinalIgnoreCase))
				{
					return true;
				}
			}
		}
		return false;
	}

	public void BeginRequestHandler(object oSender, EventArgs ea)
	{
		HttpApplication httpApplication = oSender as HttpApplication;
		System.Web.HttpContext httpContext = httpApplication?.Context;
		System.Web.HttpRequest request = httpContext.Request;
		if (SPAppRequestDiagnosticSettings.Local.TraceCacheSampleNumber > 0 && SPUtility.RandomGenerator.Next(SPAppRequestDiagnosticSettings.Local.TraceCacheSampleNumber) == 0 && IsCsomRestRequest(httpContext) && DarkDeploymentUtility.IsFeatureEnabled(ExpFeatureId.ULSRunTimeTraceCacheCsomRest, null, null) && SPUtility.CheckTraceCacheFilter())
		{
			ULS.TurnOnThreadCache();
		}
		else
		{
			ULS.TurnOffThreadCache();
		}
		ULS.SendTraceTag(5595608u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.BeginRequestHandler Begin");
		if (DarkDeploymentUtility.IsFeatureEnabled(ExpFeatureId.CBRequestClosure, null, null))
		{
			SPRotationStatus rotationStatus = SPCircuitBreakerClient.GetRotationStatus();
			if (SPGlobal.IsSPO)
			{
				if (!rotationStatus.IsInRotation)
				{
					ULS.SendTraceTag(7942817u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Unexpected, "Rotation status has been set to Out Of Rotation. Disabling HTTP Keep-Alives for this request.");
					if (httpContext.Response.Headers["Connection"] != null)
					{
						httpContext.Response.Headers["Connection"] = "close";
					}
					else
					{
						httpContext.Response.AppendHeader("Connection", "close");
					}
				}
				else
				{
					ULS.SendTraceTag(7942818u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Verbose, "Rotation status has been set to In Rotation.");
				}
			}
		}
		EnsureInitialize();
		SPRequestUsageMonitoredScope sPRequestUsageMonitoredScope = null;
		_isAnonymousStaticRequest = false;
		if (!httpContext.Items.Contains("Microsoft.SharePoint.Client.RequestId"))
		{
			httpContext.Items.Add("Microsoft.SharePoint.Client.RequestId", Guid.NewGuid());
		}
		_isPingRequest = SPRequestPing.IsPingRequest(request);
		if (_isPingRequest)
		{
			ULS.SendTraceTag(6612555u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Verbose, "Start to processing SPPING request.");
			if (_PerformanceInspector != null && _PerformanceInspector.IsInThrottling())
			{
				ULS.SendTraceTag(8263503u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.BeginRequestHandler: SPPerformanceInspector is throttling. Sending 503.");
				SPUtilityInternal.SendResponse(httpContext, 503, string.Empty, null);
			}
			ULS.SendTraceTag(6612556u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Verbose, "Start to do SPPING works.");
			SPRequestPing.DoPingWork(httpContext);
			ULS.SendTraceTag(6612557u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Verbose, "Finished SPPING works.");
			int pingReturnCode = SPRequestPing.GetPingReturnCode(SPFarm.LocalOrThrow.GetObject(_WebApplicationId) as SPWebApplication);
			ULS.SendTraceTag(6612558u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Verbose, "Start to send response.");
			ULS.SendTraceTag(8263504u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.BeginRequestHandler: SPRequestPing sending response. Sending '{0}'.", pingReturnCode);
			SPUtilityInternal.SendResponse(httpContext, pingReturnCode, string.Empty, null);
			ULS.SendTraceTag(6612559u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Verbose, "Finished sending response, start to complete the request.");
			httpApplication.CompleteRequest();
			return;
		}
		if (_RequestManagementSettingsId != Guid.Empty)
		{
			SPRequestManagementSettings sPRequestManagementSettings = (SPRequestManagementSettings)SPFarm.LocalOrThrow.GetObject(_RequestManagementSettingsId);
			if (sPRequestManagementSettings != null && sPRequestManagementSettings.IsRequestManagementEnabledForRequest(request))
			{
				_isRequestManagementRequest = true;
				sPRequestUsageMonitoredScope = new SPRequestUsageMonitoredScope(BuildRequestUsageScopeName(request, request.Url.ToString()));
				SPRequestManagementProcessResult sPRequestManagementProcessResult = sPRequestManagementSettings.ProcessRequest(httpContext);
				SPRequestManagementCounter monitor = sPRequestUsageMonitoredScope.GetMonitor<SPRequestManagementCounter>();
				if (monitor != null)
				{
					if (sPRequestManagementProcessResult.RouteTarget != null)
					{
						monitor.RequestManagementRoutedServerUrl = sPRequestManagementProcessResult.RouteTarget.Name;
					}
					monitor.RequestManagementThrottled = sPRequestManagementProcessResult.IsThrottled;
					monitor.RequestManagementUploadDuration = sPRequestManagementProcessResult.UploadDuration;
					monitor.RequestManagementResponseDuration = sPRequestManagementProcessResult.ResponseDuration;
					monitor.RequestManagementDownloadDuration = sPRequestManagementProcessResult.DownloadDuration;
				}
				if (sPRequestManagementProcessResult.IsThrottled || sPRequestManagementProcessResult.IsFailedRequest)
				{
					SPUtilityInternal.SendResponse(httpContext, 503, string.Empty, null);
				}
				else
				{
					if (sPRequestManagementProcessResult.RouteTarget != null)
					{
						ULS.SendTraceTag(5830794u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "BeginRequestHandler Completing request early due to RouteTarget!=null");
						httpApplication.CompleteRequest();
						return;
					}
					_isRequestManagementRequest = false;
				}
			}
		}
		if (!string.IsNullOrEmpty(request.PathInfo) && request.PathInfo.EndsWith(".css", StringComparison.OrdinalIgnoreCase))
		{
			ULS.SendTraceTag(5830795u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "BeginRequestHandler Completing request prematurely due to potential spoof .css issue");
			httpApplication.CompleteRequest();
			return;
		}
		string filePath = request.FilePath;
		string text = filePath.ToLowerInvariant();
		_isAnonymousStaticRequest = IsAnonymousStaticRequest(text);
		if (_isAnonymousStaticRequest)
		{
			ULS.SendTraceTag(5830796u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "BeginRequestHandler Returning due to request for anonymous static content IIS can serve w/o SharePoint");
			return;
		}
		_aggregateResourceTally = SPAggregateResourceTally.EstablishNew(httpContext);
		try
		{
			RedirectForLayoutsPage(httpContext);
		}
		catch (ThreadAbortException)
		{
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(800408u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.High, "Exception when trying redirect for {0}: {1}", text, ex2.ToString());
		}
		if (sPRequestUsageMonitoredScope == null)
		{
			_isRequestManagementRequest = false;
			sPRequestUsageMonitoredScope = new SPRequestUsageMonitoredScope(BuildRequestUsageScopeName(request, request.Url.ToString()));
		}
		using (new SPMonitoredScope("BeginRequestHandler", 100u, new SPSqlQueryCounter(0)))
		{
			SPRequestsProfiler.Local.RequestBegin();
			try
			{
				HttpCapabilitiesBase browser = httpContext.Request.Browser;
				if (browser != null)
				{
					string preferredRequestEncoding = browser.PreferredRequestEncoding;
					if (!string.IsNullOrEmpty(preferredRequestEncoding))
					{
						Encoding encoding = Encoding.GetEncoding(preferredRequestEncoding);
						httpContext.Request.ContentEncoding = encoding;
					}
					_isMobileRequest = SPMobileUtility.IsMobilePageRequest(httpContext, browser);
					if (SPUtility.IsAccessibilityMode(httpContext.Request))
					{
						httpContext.Request.ServerVariables["VTI_IS_ACCESSIBILITY_MODE"] = "1";
					}
					if (browser.Crawler)
					{
						httpContext.Request.ServerVariables["VTI_IS_CRAWLER"] = "1";
					}
				}
			}
			catch
			{
			}
			string text2 = request.Headers["Translate"];
			SQM.DpIncrementOne(SQMDP.DATAID_REQUESTALLPAGE);
			bool flag = true;
			string text3 = null;
			if (text2 != null && text2.Length > 0 && (text2[0] == 'F' || text2[0] == 'f'))
			{
				flag = false;
			}
			httpContext.Items["HTTP_VTI_SCRIPT_NAME"] = request.RawUrl;
			int num = -1;
			int num2 = 0;
			RequestPathIndex = PathIndex.Other;
			string[] array = s_PathsToRewrite;
			foreach (string str in array)
			{
				if ((num = SPUtilityInternal.StsBinaryCompareIndexOf(text, str)) != -1)
				{
					break;
				}
				num2++;
			}
			string text4 = string.Empty;
			if (num >= 0)
			{
				RequestPathIndex = (PathIndex)(num2 + 1);
				string text5 = null;
				string text6 = null;
				string text7 = null;
				if (RequestPathIndex == PathIndex._vti_bin && text.EndsWith("asmx", StringComparison.OrdinalIgnoreCase))
				{
					int num3 = request.RawUrl.IndexOf('?');
					if (num3 > 0)
					{
						num3++;
						string text8 = request.RawUrl.Substring(num3);
						if (text8.StartsWith("wsdl", ignoreCase: true, CultureInfo.InvariantCulture))
						{
							text3 = "/_vti_bin/wswsdl.aspx";
						}
						else if (text8.StartsWith("disco", ignoreCase: true, CultureInfo.InvariantCulture))
						{
							text3 = "/_vti_bin/wsdisco.aspx";
						}
					}
				}
				else if (RequestPathIndex == PathIndex._vti_bin && text.EndsWith("/cellstorage.svc"))
				{
					if (SPFarm.CheckFlag(ServerDebugFlags.EnableCobaltAshx) && !SPFarm.CheckFlag(ServerDebugFlags.DisableCobaltAshx))
					{
						text7 = "/_vti_bin/cobalt.ashx";
					}
					else if (httpContext.Request.Url.Scheme == "https")
					{
						text5 = "/_vti_bin/cellstorage.https.svc";
					}
					if (DarkDeploymentUtility.IsFeatureEnabled(ExpFeatureId.PerfNetworkTelemetry, null, null) && httpContext.Response != null && httpContext.Response.Filter != null)
					{
						httpContext.Response.Filter = new HttpOutputInspectionStream(httpContext.Response.Filter, httpContext);
						httpContext.Items["PerfNetInfo"] = "1";
					}
				}
				else if (RequestPathIndex == PathIndex._vti_bin && text.EndsWith(".json", StringComparison.OrdinalIgnoreCase))
				{
					if (httpContext.Request.Url.AbsolutePath.EndsWith(".json", StringComparison.OrdinalIgnoreCase))
					{
						ULS.SendTraceTag(5830797u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "BeginRequestHandler Returning early with 403 Forbidden due to SOAP method sent to a json endpoint");
						httpApplication.Response.Clear();
						httpApplication.Response.StatusCode = 403;
						httpApplication.CompleteRequest();
						return;
					}
				}
				else if (RequestPathIndex == PathIndex._api)
				{
					int num4 = text.IndexOf("/_api/", StringComparison.OrdinalIgnoreCase);
					text6 = "/_vti_bin/client.svc/";
					if (num4 >= 0)
					{
						text6 += filePath.Substring(num4 + "/_api/".Length);
					}
					RequestPathIndex = PathIndex._vti_bin;
				}
				else if (RequestPathIndex == PathIndex._metadata_v1_json)
				{
					int num5 = text.IndexOf("/_layouts/15/metadata/json/1", StringComparison.OrdinalIgnoreCase);
					text4 = SPUtility.LAYOUTS_LATESTVERSION + "jsonmetadata.ashx";
					if (num5 >= 0)
					{
						text4 += filePath.Substring(num5 + "/_layouts/15/metadata/json/1".Length);
					}
					RequestPathIndex = PathIndex._layouts;
				}
				else if (RequestPathIndex == PathIndex._root_metadata_v1_json)
				{
					int num6 = text.IndexOf("/_layouts/15/metadata/json/1/rootcertificate", StringComparison.OrdinalIgnoreCase);
					text4 = SPUtility.LAYOUTS_LATESTVERSION + "jsonmetadata.ashx";
					if (num6 >= 0)
					{
						string text9 = filePath.Substring(num6 + "/_layouts/15/metadata/json/1".Length);
						if (!string.IsNullOrWhiteSpace(text9))
						{
							text4 += text9;
						}
					}
					RequestPathIndex = PathIndex._layouts;
				}
				if (flag && text3 != null)
				{
					_ = SPAlternateUrl.ContextUri;
					RewriteAndStorePath(httpContext, text3);
				}
				else if (text5 != null)
				{
					_ = SPAlternateUrl.ContextUri;
					RewriteAndStorePath(httpContext, text5);
				}
				else if (text6 != null)
				{
					_ = SPAlternateUrl.ContextUri;
					RewriteAndStorePath(httpContext, text6);
				}
				else if (text7 != null)
				{
					_ = SPAlternateUrl.ContextUri;
					RewriteAndStorePath(httpContext, text7);
				}
				else if (!string.IsNullOrWhiteSpace(text4))
				{
					_ = SPAlternateUrl.ContextUri;
					RewriteAndStorePath(httpContext, text4);
				}
				else
				{
					bool flag2 = ShouldSkipAuth(httpContext.Request.FilePath);
					if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SharedAccessSpeedup))
					{
						ULS.SendTraceTag(6304770u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Verbose, "Fast Shared Access flight disabled, we will server.TransferRequest if necessary.");
						flag2 = false;
					}
					if (num > 0)
					{
						_ = SPAlternateUrl.ContextUri;
						string text10 = httpContext.Request.FilePath.Substring(num);
						if (IsAnonymousVtiBinRequest(text10) && !flag2)
						{
							bool invalidUnicode = false;
							string value = SPHttpUtility.UrlPathEncode(httpContext.Request.RawUrl, allowHashParameter: true, encodeUnicodeCharacters: true, ref invalidUnicode);
							httpContext.Request.Headers.Add("VTI_ANONSVC_PATH", value);
							httpContext.Server.TransferRequest(text10 + httpContext.Request.PathInfo, preserveForm: true, null, httpContext.Request.Headers);
							httpContext.Response.End();
						}
						RewriteAndStorePath(httpContext, text10);
					}
					SPUtilityInternal.SetLayoutsFlag(System.Web.HttpContext.Current, value: true);
				}
				string text11 = httpContext.Request.FilePath.ToLowerInvariant();
				if (RequestPathIndex == PathIndex._vti_bin || (s_isAdminWebApp && RequestPathIndex == PathIndex._vti_adm))
				{
					SPContext.SetShouldInitThreadCultureWhenContextWebIsInited(httpContext);
				}
				if (!IsStaticPageRequest(text11) && SPUtility.IsAppWebUrl1(SPAlternateUrl.ContextUri, verifyAppDomain: true))
				{
					if (text11.StartsWith("/_vti_bin/client.svc", StringComparison.Ordinal))
					{
						text11 = "/_vti_bin/client.svc";
					}
					InitValidEndpointsForApps();
					if (s_validEndpointsForApps == null || (!s_validEndpointsForApps.ContainsKey(text11) && !text11.Equals("/_layouts/15/lightbox.aspx", StringComparison.Ordinal)) || AppManagementService.DoesAppDeniedEndPointExist(text11))
					{
						ULS.SendTraceTag(1413465u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "Endpoint {0}, is not accessible in the scope of an app. Returning a 403.", text);
						httpApplication.Response.Clear();
						httpApplication.Response.StatusCode = 403;
						httpApplication.Response.Output.Write(SPEncode.HtmlEncode(SPResource.GetString("FileNotAccessibleInApps", text)));
						httpApplication.CompleteRequest();
						return;
					}
				}
			}
			else if (num == -1)
			{
				_ = SPUtility.OriginalServerRelativeRequestUrl;
			}
			if (RequestPathIndex == PathIndex._vti_bin && (text.IndexOf("/client.svc", StringComparison.OrdinalIgnoreCase) >= 0 || text.IndexOf("/_api", StringComparison.OrdinalIgnoreCase) >= 0))
			{
				httpContext.SetSessionStateBehavior(SessionStateBehavior.Disabled);
			}
			if (!flag && text3 == null && (SPUtility.StsCompareStrings(request.RequestType, "GET") || SPUtility.StsCompareStrings(request.RequestType, "HEAD") || SPUtility.StsCompareStrings(request.RequestType, "POST")))
			{
				httpContext.Request.ServerVariables["VTI_USE_OWSSVR"] = "1";
			}
			if (SPUtility.StsCompareStrings(request.RequestType, "OPTIONS") || SPUtility.StsCompareStrings(request.RequestType, "MKCOL") || SPUtility.StsCompareStrings(request.RequestType, "PUT") || SPUtility.StsCompareStrings(request.RequestType, "PROPFIND") || SPUtility.StsCompareStrings(request.RequestType, "PROPPATCH") || SPUtility.StsCompareStrings(request.RequestType, "DELETE") || SPUtility.StsCompareStrings(request.RequestType, "MOVE") || SPUtility.StsCompareStrings(request.RequestType, "COPY") || SPUtility.StsCompareStrings(request.RequestType, "GETLIB") || SPUtility.StsCompareStrings(request.RequestType, "LOCK") || SPUtility.StsCompareStrings(request.RequestType, "UNLOCK"))
			{
				httpContext.Request.ServerVariables["VTI_USE_OWSSVR"] = "1";
			}
			_exclusion = IsExcludedPath(request.FilePath);
			if (SPWebService.ContentService.SiteRedirectionEnabled)
			{
				SPSite sPSite = null;
				string text12 = null;
				try
				{
					sPSite = new SPSite(SPFarm.Local, SPAlternateUrl.ContextUri, contextSite: true);
				}
				catch (FileNotFoundException ex3)
				{
					ULS.SendTraceTag(5256704u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "Site at [{0}] is not found in the current farm, the request is being redirect to [{1}]", text12, ex3.FileName);
					text12 = ex3.FileName;
				}
				finally
				{
					sPSite?.Close();
				}
				if (!string.IsNullOrEmpty(text12))
				{
					httpContext.Response.Redirect(text12, endResponse: true);
				}
			}
			RestoreOriginalPath();
		}
		ULS.SendTraceTag(5595609u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.BeginRequestHandler End");
	}

	private static string BuildRequestUsageScopeName(System.Web.HttpRequest req, string uri)
	{
		string text = uri;
		if (uri != null)
		{
			text = Uri.EscapeUriString(uri);
		}
		string text2 = req.Headers["SOAPAction"];
		if (!string.IsNullOrEmpty(text2))
		{
			int num = text2.LastIndexOf('/');
			if (num > 0)
			{
				string text3 = text2.Substring(num + 1);
				if (!string.IsNullOrWhiteSpace(text3))
				{
					text2 = text3;
				}
			}
			return string.Format(CultureInfo.InvariantCulture, "Request ({0}:{1}:{2})", new object[3] { req.HttpMethod, text, text2 });
		}
		return string.Format(CultureInfo.InvariantCulture, "Request ({0}:{1})", new object[2] { req.HttpMethod, text });
	}

	private static bool IsDatabaseAspxPageRequest(System.Web.HttpContext context, bool exclusion, string filePath)
	{
		bool result = false;
		if (!exclusion && context != null && filePath != null)
		{
			if (context.Items["ErrorText"] != null)
			{
				return false;
			}
			if (filePath.EndsWith(".aspx", StringComparison.OrdinalIgnoreCase))
			{
				System.Web.HttpRequest request = context.Request;
				if (SPUtility.StsCompareStrings(request.RequestType, "GET") || SPUtility.StsCompareStrings(request.RequestType, "POST") || SPUtility.StsCompareStrings(request.RequestType, "HEAD"))
				{
					result = true;
				}
			}
		}
		return result;
	}

	private static bool IsLayoutsAspxPageGetRequest(System.Web.HttpContext context, string filePath)
	{
		bool result = false;
		if (context != null && context.Request != null && !string.IsNullOrEmpty(filePath))
		{
			if (context.Items["ErrorText"] != null)
			{
				return false;
			}
			if (filePath.StartsWith("/_layouts/", StringComparison.OrdinalIgnoreCase) && filePath.EndsWith(".aspx", StringComparison.OrdinalIgnoreCase))
			{
				string requestType = context.Request.RequestType;
				if (SPUtility.StsCompareStrings(requestType, "GET"))
				{
					result = true;
				}
			}
		}
		return result;
	}

	private static bool IsMobileAspxPageRequest(System.Web.HttpContext context, string filePath)
	{
		bool result = false;
		if (context != null && !string.IsNullOrEmpty(filePath))
		{
			if (context.Items["ErrorText"] != null)
			{
				return false;
			}
			if (_layoutsMobileDirectoryRegex.IsMatch(filePath) && SPMobileUtility.GetCorrespondedPcPageUrl(filePath) != null)
			{
				result = true;
			}
		}
		return result;
	}

	private static void InitValidEndpointsForApps()
	{
		if (s_validEndpointsForApps != null)
		{
			return;
		}
		lock (s_virtualServerDataInitializedSyncObject)
		{
			if (s_validEndpointsForApps != null)
			{
				return;
			}
			using (Microsoft.SharePoint.Utilities.SecurityContext.RevertToSelf())
			{
				string searchPattern = "validAppEndpoints*.xml";
				string versionedGenericSetupPath = SPUtility.GetVersionedGenericSetupPath("Template\\xml", 15);
				DirectoryInfo directoryInfo = new DirectoryInfo(versionedGenericSetupPath);
				FileInfo[] files = directoryInfo.GetFiles(searchPattern);
				if (files.Length == 0)
				{
					return;
				}
				Dictionary<string, bool> dictionary = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
				FileInfo[] array = files;
				foreach (FileInfo fileInfo in array)
				{
					try
					{
						FileStream fileStream = fileInfo.OpenRead();
						using (XmlTextReader xmlTextReader = new XmlTextReader(fileStream))
						{
							xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
							xmlTextReader.MoveToContent();
							while (xmlTextReader.Read())
							{
								if (xmlTextReader.LocalName == "Endpoint")
								{
									string key = xmlTextReader.ReadInnerXml();
									dictionary[key] = true;
								}
							}
						}
						fileStream.Close();
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1413466u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.High, "Failed to read validEndpoints xml file named {0}, exception {1}", fileInfo.Name, ex.ToString());
					}
				}
				s_validEndpointsForApps = dictionary;
			}
		}
	}

	internal static void InitContextWeb(System.Web.HttpContext context, SPWeb web)
	{
		if (context == null || context.Request == null)
		{
			return;
		}
		string filePath = context.Request.FilePath;
		bool exclusion = IsExcludedPath(filePath);
		if (IsDatabaseAspxPageRequest(context, exclusion, filePath))
		{
			SPRequestModuleData requestData = SPRequestModuleData.GetRequestData(context, filePath, allowCreate: true);
			using (new SPMonitoredScope("MondoSproc Request. It might hit template cache miss which could be slow.", 50u, new SPSqlQueryCounter(), new SPRequestUsageCounter()))
			{
				requestData.GetFileForRequest(context, web, exclusion, filePath);
			}
		}
	}

	private void InitCurrentAppPrincipalToken(System.Web.HttpContext context)
	{
		if (context != null)
		{
			SPAppPrincipalToken currentAppPrincipalToken = null;
			SPAppRequestContext.InitCurrent(context);
			if (SPAppRequestContext.Current != null)
			{
				currentAppPrincipalToken = SPAppRequestContext.Current.CreateAppPrincipalToken();
			}
			SPSecurity.SetCurrentAppPrincipalToken(currentAppPrincipalToken);
		}
	}

	private void PostResolveRequestCacheHandler(object oSender, EventArgs ea)
	{
		ULS.SendTraceTag(5595610u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.PostResolveRequestCacheHandler Begin");
		if (_isAnonymousStaticRequest)
		{
			return;
		}
		System.Web.HttpContext httpContext = ((!(oSender is HttpApplication httpApplication)) ? null : httpApplication.Context);
		_ = httpContext?.Handler;
		if (httpContext != null && httpContext.Request != null)
		{
			using (new SPMonitoredScope("PostResolveRequestCacheHandler", 100u, new SPSqlQueryCounter()))
			{
				System.Web.HttpResponse response = httpContext.Response;
				if (_PerformanceInspector != null)
				{
					response.AddHeader("X-SharePointHealthScore", Convert.ToString(_PerformanceInspector.HealthScore, CultureInfo.InvariantCulture));
					if (_RequestManagementSettingsId != Guid.Empty)
					{
						SPRequestManagementSettings sPRequestManagementSettings = (SPRequestManagementSettings)SPFarm.LocalOrThrow.GetObject(_RequestManagementSettingsId);
						if (sPRequestManagementSettings != null && sPRequestManagementSettings.IsRequestManagementServiceOnline())
						{
							sPRequestManagementSettings.RoutingMachineHealth.SetHealthForMachine(SPServer.LocalOrThrow.Address, _PerformanceInspector.HealthScore);
						}
					}
				}
				if (_PerformanceInspector != null && _PerformanceInspector.IsInThrottling() && _PerformanceInspector.ShouldThrottleRequest(httpContext.Request) && !IsIgnoreThrottling(httpContext.Request.Url.LocalPath))
				{
					if (SPRequestUsageMonitoredScope.Local != null)
					{
						SPRequestUsageMonitoredScope.Local.UsageLimitData = string.Format("Type=\"{0}\", ThrottleLevel=\"{1}\"", "HealthScoreTenThrottling", PerformanceInspector.CurrentServerThrottleLevel);
					}
					httpContext.Items[RequestIsThrottledFlag] = 1;
					SPRequestsProfiler.Local.RequestReject();
					SPMonitoredScope parent = SPMonitoredScope.Current.Parent;
					if (parent != null)
					{
						ULS.SendTraceTag(8263505u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.PostResolveRequestCacheHandler: Could not get SPMonitoredScope. Sending 503.");
						SPUtilityInternal.SendResponse(httpContext, 503, SPPerformanceInspector.CreateServerBusyPage(parent.Id), "text/html");
					}
				}
				string filePath = httpContext.Request.FilePath;
				if (DarkDeploymentUtility.IsFeatureEnabled(ExpFeatureId.SPPPLATRedirectAppLayoutsRequestsToIsolatedDomain, null, null) && IsLayoutsAspxPageGetRequest(httpContext, filePath))
				{
					SPWeb contextWeb = GetContextWeb(httpContext);
					SPUtility.RedirectToIsolatedDomainForAppWeb(httpContext, contextWeb);
				}
				if (_isMobileRequest)
				{
					HandleMobilePageRequest(httpContext);
				}
				if (!_isMobileRequest && IsMobileAspxPageRequest(httpContext, filePath))
				{
					HandleMobileRedirect(httpContext);
				}
				if (IsDatabaseAspxPageRequest(httpContext, _exclusion, filePath))
				{
					SPWeb contextWeb2 = GetContextWeb(httpContext);
					if (!_isMobileRequest && SPTouchAppHelper.IsClientSupportedByTouchApp(httpContext, contextWeb2) && !string.IsNullOrEmpty(SPTouchAppHelper.GetTouchAppUrl(contextWeb2, httpContext.Request)))
					{
						HandleMobilePageRequest(httpContext);
					}
					if (SPRequestParameterUtility.QueryStringEquals(httpContext.Request, "contents", "1", StringComparison.OrdinalIgnoreCase))
					{
						HandleContentsRequest(httpContext, contextWeb2);
					}
					SPUser currentUser = contextWeb2.CurrentUser;
					if (SPUtility.ContextCompatibilityLevel >= 15 && currentUser != null && !SPUtility.IsUserAnonymous && currentUser.RegionalSettings != null && contextWeb2.Site.WebApplication.UserSettingsProvider != null && contextWeb2.Site.WebApplication.UserSettingsProvider.IsValid() && !currentUser.IsUserSettingsSyncedWithProvider)
					{
						HandleUserSettingsNotInitialized(httpContext, contextWeb2);
					}
					_SPRequestModuleData = SPRequestModuleData.GetRequestData(httpContext, null, allowCreate: false);
					if (_SPRequestModuleData == null || _SPRequestModuleData.RequestedFile == null)
					{
						ULS.SendTraceTag(8263506u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.PostResolveRequestCacheHandler: Could not get SPRequestModuleData. Sending 404.");
						SPUtilityInternal.Send404(httpContext);
					}
				}
				if (!filePath.StartsWith("/_layouts/", StringComparison.OrdinalIgnoreCase) && !IsExcludedPath(filePath))
				{
					httpContext.Request.ServerVariables["VTI_IS_INCLUDED_PATH"] = "1";
				}
				SPAggregateResourceTallyHelper.Send429ThrottledHttpResponseOnResourceBudgetExceededException(delegate
				{
					SPAggregateResourceTally.CheckCurrent(SPResourceKind.FrontEndCPU, 0);
				}, httpContext);
				if (SPAnonymousResourceTallyCache.IsRequestValidForThrottling(httpContext))
				{
					SPAggregateResourceTallyHelper.Send429ThrottledHttpResponseOnResourceBudgetExceededException(delegate
					{
						SPAggregateResourceTally.CheckCurrent(SPResourceKind.AnonymousPageViews, 0);
					}, httpContext);
				}
			}
		}
		ULS.SendTraceTag(5595611u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.PostResolveRequestCacheHandler End");
	}

	internal static SPWeb GetContextWeb(System.Web.HttpContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		SPWeb contextWeb = SPControl.GetContextWeb(context);
		if (contextWeb == null)
		{
			ULS.SendTraceTag(8263507u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "Could not get SPWeb from context so sending 404/503.");
			context.Response.StatusCode = 503;
			context.Response.StatusDescription = "server error";
			SPUtilityInternal.Send404(context);
		}
		return contextWeb;
	}

	internal static void SetUseDefaultCachePolicy(System.Web.HttpContext context, bool value)
	{
		if (context != null)
		{
			if (!string.IsNullOrEmpty(context.Items["CacheHeadersSet"] as string))
			{
				throw new InvalidOperationException();
			}
			if (!value)
			{
				context.Items["DisableSettingBrowserCacheHeaders"] = "1";
			}
			else
			{
				context.Items["DisableSettingBrowserCacheHeaders"] = null;
			}
			return;
		}
		throw new InvalidOperationException();
	}

	internal static bool IsUsingDefaultCachePolicy(System.Web.HttpContext context)
	{
		if (context == null)
		{
			return true;
		}
		return string.IsNullOrEmpty(context.Items["DisableSettingBrowserCacheHeaders"] as string);
	}

	internal static void SetBrowserCacheHeaders(Page page, System.Web.HttpContext context)
	{
		if (IsUsingDefaultCachePolicy(context) && context != null && !page.IsPostBack)
		{
			SPUtility.SetBrowserCacheHeaders(context);
			context.Items["CacheHeadersSet"] = "1";
		}
	}

	internal static void SetBrowserNoCacheHeaders(System.Web.HttpContext context, bool disableBrowsingHistory)
	{
		HttpCachePolicy cache = context.Response.Cache;
		cache.SetNoStore();
		cache.SetCacheability(HttpCacheability.NoCache);
		cache.SetRevalidation(HttpCacheRevalidation.AllCaches);
		if (disableBrowsingHistory)
		{
			cache.SetAllowResponseInBrowserHistory(allow: false);
		}
	}

	private void AcquireRequestStateHandler(object oSender, EventArgs ea)
	{
		if (!_isAnonymousStaticRequest)
		{
			ULS.SendTraceTag(2470541u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.AcquireRequestStateHandler");
		}
	}

	private void PostAcquireRequestStateHandler(object oSender, EventArgs ea)
	{
		ULS.SendTraceTag(5595612u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.PostAcquireRequestStateHandler Begin");
		if (_isAnonymousStaticRequest)
		{
			return;
		}
		System.Web.HttpContext httpContext = ((!(oSender is HttpApplication httpApplication)) ? null : httpApplication.Context);
		try
		{
			if (httpContext != null && httpContext.Session != null && httpContext.Session.Mode != SessionStateMode.Off)
			{
				if (httpContext.Session.SessionID != null)
				{
					SPThreadContext.Items["HttpSessionState.SessionID"] = httpContext.Session.SessionID;
				}
				else
				{
					httpContext.Session.Add("LogSession", true);
				}
			}
		}
		catch
		{
		}
		ULS.SendTraceTag(5595613u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.PostAcquireRequestStateHandler End");
	}

	private void PreSendRequestHeaders(object oSender, EventArgs ea)
	{
		ULS.SendTraceTag(5595614u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Verbose, "SPRequestModule.PreSendRequestHeaders Begin");
		if (_isAnonymousStaticRequest || _isPingRequest)
		{
			return;
		}
		System.Web.HttpContext httpContext = ((!(oSender is HttpApplication httpApplication)) ? null : httpApplication.Context);
		Page page = ((httpContext == null) ? null : (httpContext.Handler as Page));
		if (httpContext == null || httpContext.Items.Contains("SPRequestHeadersAdded") || httpContext.Items["SPRequestManagementRouted"] != null)
		{
			return;
		}
		httpContext.Items["SPRequestHeadersAdded"] = true;
		using (new SPMonitoredScope("PreSendRequestHeaders", 100u, new SPSqlQueryCounter(0)))
		{
			try
			{
				SPMonitoredScope current = SPMonitoredScope.Current;
				if (current != null)
				{
					string value = current.Id.ToString();
					httpContext.Response.AddHeader("SPRequestGuid", value);
					httpContext.Response.AddHeader("request-id", value);
				}
				else
				{
					ULS.SendTraceTag(1622691u, ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Monitorable, "Cannot get SPRequestUsageMonitoredScope");
				}
				string text = httpContext.Response.Headers["Access-Denied"];
				if (!string.IsNullOrEmpty(text) && text.Equals("REQUEST_ACCESS_DENIED_RESPONSE", StringComparison.OrdinalIgnoreCase))
				{
					ULS.SendTraceTag(1718903609u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "Access Denied: PreSendRequestHeaders, insufficient permission.");
					httpContext.Response.Headers.Remove("Access-Denied");
					SPUtility.HandleAccessDenied(httpContext);
				}
				if (_SPRequestModuleData != null && _SPRequestModuleData.RequestedFile != null)
				{
					SPWeb contextWeb = SPControl.GetContextWeb(httpContext);
					if (contextWeb != null)
					{
						SPControl.SetResponseCookies(httpContext, contextWeb);
					}
				}
				if (page != null && _SPRequestModuleData != null && _SPRequestModuleData.RequestedFile != null)
				{
					SetBrowserCacheHeaders(page, httpContext);
				}
				if (httpContext.Items["CanaryValidationFailure"] != null)
				{
					httpContext.Response.StatusCode = 403;
					httpContext.Response.StatusDescription = "FORBIDDEN";
				}
				SPUtility.AddCanaryHeaderToResponse(httpContext);
				SPUtility.AddHstsHeaderToResponse(httpContext);
				if (!httpContext.Items.Contains(AllowFramingFlag) && ContextCompatibilityLevel != 14)
				{
					httpContext.Response.AddHeader("X-FRAME-OPTIONS", "SAMEORIGIN");
				}
				string value2 = httpContext.Items["client-request-id"] as string;
				if (!string.IsNullOrEmpty(value2))
				{
					httpContext.Response.AddHeader("client-request-id", value2);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2121946u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "An Exception occurred when setting the headers in PreSendRequestHeaders. This is error is ignorable in most cases. Error: {0}", ex.ToString());
			}
			if (httpContext != null && httpContext.Items.Contains(RequestIsThrottledFlag))
			{
				int num = _PerformanceInspector.Interval / 1000;
				httpContext.Response.AddHeader("Retry-After", num.ToString(CultureInfo.InvariantCulture));
				httpContext.Response.AddHeader(SPConstants.SharePointErrorHeader, "2");
			}
			if (httpContext != null && httpContext.Items["Send401ForceAuthenticationContextItemKey"] != null && (bool)httpContext.Items["Send401ForceAuthenticationContextItemKey"] && httpContext.Response.StatusCode != 401)
			{
				ULS.SendTraceTag(2376602u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "Updating StatusCode from {0} to 401", httpContext.Response.StatusCode);
				httpContext.Response.StatusCode = 401;
				httpContext.ApplicationInstance.CompleteRequest();
			}
		}
		ULS.SendTraceTag(5595615u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.PreSendRequestHeaders End");
	}

	private void RestoreOriginalPath()
	{
		if (_newPath != null && !_originalPathRestored)
		{
			string text = _originalPath;
			if (string.IsNullOrEmpty(text))
			{
				Uri contextUri = SPAlternateUrl.ContextUri;
				text = ((contextUri == null) ? null : contextUri.AbsolutePath);
			}
			if (!string.IsNullOrEmpty(text))
			{
				RewritePath(System.Web.HttpContext.Current, text);
				_originalPathRestored = true;
			}
		}
	}

	private string UsageRequestTitle(SPContext spcontext)
	{
		string result = string.Empty;
		if (spcontext != null)
		{
			string peekDisplayName = spcontext.PeekDisplayName;
			if (!string.IsNullOrEmpty(peekDisplayName))
			{
				result = peekDisplayName;
			}
			else
			{
				string peekRootFolderUrl = spcontext.PeekRootFolderUrl;
				string peekListTitle = spcontext.PeekListTitle;
				if (!string.IsNullOrEmpty(peekRootFolderUrl))
				{
					string text = peekRootFolderUrl;
					if (text.EndsWith("/", StringComparison.OrdinalIgnoreCase))
					{
						text = text.Substring(0, text.LastIndexOf('/'));
					}
					int num = text.LastIndexOf('/');
					if (-1 == num)
					{
						if (text.Length > 0)
						{
							result = (('/' == text[0]) ? text.Substring(1) : text);
						}
						else if (peekListTitle != null)
						{
							result = peekListTitle;
						}
					}
					else
					{
						result = text.Substring(num + 1);
					}
				}
				else if (peekListTitle != null)
				{
					result = peekListTitle;
				}
			}
		}
		return result;
	}

	private void PostAuthenticateRequestHandler(object oSender, EventArgs ea)
	{
		ULS.SendTraceTag(5595616u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.PostAuthenticateRequestHandler Begin");
		HttpApplication httpApplication = oSender as HttpApplication;
		System.Web.HttpContext context = httpApplication.Context;
		string currentUserName = SPCurrentUsernameMonitor.GetCurrentUserName();
		if (!string.IsNullOrEmpty(currentUserName))
		{
			DeveloperDashboard.MatchUserULSConditions(currentUserName);
		}
		if (_isAnonymousStaticRequest)
		{
			return;
		}
		InitCurrentAppPrincipalToken(context);
		SPUserResourceTallyCache.ApplyToThread(context);
		SPAppResourceTallyCache.ApplyToThread(context);
		if ((context != null) & (context.Request != null))
		{
			SPAggregateResourceTallyHelper.Send429ThrottledHttpResponseOnResourceBudgetExceededException(delegate
			{
				SPAggregateResourceTally.CheckCurrent(SPResourceKind.FrontEndCPU, 0);
			}, context);
			if (SPAnonymousResourceTallyCache.IsRequestValidForThrottling(context))
			{
				SPAggregateResourceTallyHelper.Send429ThrottledHttpResponseOnResourceBudgetExceededException(delegate
				{
					SPAggregateResourceTally.CheckCurrent(SPResourceKind.AnonymousPageViews, 0);
				}, context);
			}
			SPAggregateResourceTallyHelper.Send503HttpResponseOnResourceBudgetExceededException(delegate
			{
				if (!IsReadRequest(context.Request))
				{
					SPAggregateResourceTally.CheckCurrent(SPResourceKind.FileStreamBytesWritten, 0);
				}
				SPAggregateResourceTally.CheckCurrent(SPResourceKind.FileStreamBytesRead, 0);
			}, context, GetRetryAfterInterval, "Throttled : Too much I/O consumed.");
		}
		if (context == null || context.Request == null || context.Request.Browser == null || context.Request.Browser.Browser == null)
		{
			return;
		}
		SPUtility.CacheThreadIdentity();
		SPRequestUsageMonitoredScope.CheckDevDashboardForUser(context);
		using (new SPMonitoredScope("PostAuthenticateRequestHandler", 100u, new SPSqlQueryCounter(0)))
		{
			System.Web.HttpResponse response = context.Response;
			SPWebApplication.Lookup(SPAlternateUrl.ContextUri);
			if (response != null && _PerformanceInspector != null && context.Request.FilePath.EndsWith("debugthrottle", StringComparison.OrdinalIgnoreCase) && _PerformanceInspector.ShowDebugPage)
			{
				if (SPFarm.CurrentUserIsBoxAdministrator())
				{
					response.Write(_PerformanceInspector.CreateDebugPage());
					response.StatusCode = 200;
				}
				else
				{
					response.StatusCode = 403;
				}
				response.End();
				return;
			}
			if (_originalPathRestored)
			{
				RewritePath(context, _newPath);
				_originalPathRestored = false;
			}
			if (IsAnonymousVtiBinRequest(context.Request.Path))
			{
				string text = context.Request.Headers["VTI_ANONSVC_PATH"];
				if (!string.IsNullOrEmpty(text))
				{
					Uri contextUri = new Uri(SPAlternateUrl.ContextUri, text);
					SPAlternateUrl.SetContextUri(contextUri);
				}
				return;
			}
			bool flag = context.Request.Browser.Browser.ToUpper(CultureInfo.InvariantCulture).IndexOf("IE") > -1;
			bool flag2 = false;
			bool flag3 = false;
			Uri contextUri2 = SPAlternateUrl.ContextUri;
			SPIisSettings settingsForContext = SPClaimProviderManager.GetSettingsForContext(contextUri2);
			if (settingsForContext != null && settingsForContext.OnlyUseWindowsClaimsAuthenticationProvider)
			{
				flag2 = true;
			}
			if (settingsForContext != null)
			{
				flag3 = settingsForContext.AllowAnonymous;
				ULS.SendTraceTag(2373642u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "Value for isAnonymousAllowed is : {0}", flag3);
			}
			bool flag4 = SPSecurity.AuthenticationMode == AuthenticationMode.Forms && !flag2;
			bool flag5 = !flag4;
			ULS.SendTraceTag(2373643u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "Value for checkAuthenticationCookie is : {0}", flag5);
			bool flag6 = false;
			string text2 = context.Request.FilePath.ToLowerInvariant();
			if (flag5)
			{
				Uri uri = null;
				try
				{
					uri = context.Request.UrlReferrer;
				}
				catch (UriFormatException)
				{
				}
				if (IsShareByLinkPage(context) || IsAnonymousVtiBinPage(context) || IsAnonymousDynamicRequest(context) || context.Request.Path.StartsWith(signoutPathRoot) || context.Request.Path.StartsWith(signoutPathPrevious) || context.Request.Path.StartsWith(signoutPathCurrent) || context.Request.Path.StartsWith(startPathRoot) || context.Request.Path.StartsWith(startPathPrevious) || context.Request.Path.StartsWith(startPathCurrent) || (uri != null && (SPUtility.StsCompareStrings(uri.AbsolutePath, signoutPathRoot) || SPUtility.StsCompareStrings(uri.AbsolutePath, signoutPathPrevious) || SPUtility.StsCompareStrings(uri.AbsolutePath, signoutPathCurrent))))
				{
					flag5 = false;
					flag6 = true;
				}
			}
			if (!context.User.Identity.IsAuthenticated)
			{
				if (flag4)
				{
					if (RequestPathIndex == PathIndex._layouts)
					{
						Uri uri2 = null;
						try
						{
							uri2 = context.Request.UrlReferrer;
						}
						catch (UriFormatException)
						{
						}
						if (uri2 != null)
						{
							string absolutePath = uri2.AbsolutePath;
							if (s_LoginUrl == null)
							{
								ULS.SendTraceTag(2470943u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Unexpected, "LoginUrl is unset for request to '{0}'.", SPAlternateUrl.ContextUri);
							}
							else if (absolutePath.EndsWith(s_LoginUrl, StringComparison.OrdinalIgnoreCase) && (text2.EndsWith(".css", StringComparison.OrdinalIgnoreCase) || text2.EndsWith(".js", StringComparison.OrdinalIgnoreCase)))
							{
								context.SkipAuthorization = true;
							}
						}
					}
				}
				else if (!flag6 && settingsForContext != null && settingsForContext.UseClaimsAuthentication && !settingsForContext.AllowAnonymous)
				{
					if (flag2)
					{
						ULS.SendTraceTag(1431306u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Claims Windows Sign-In: Sending 401 for request '{0}' because the user is not authenticated and resource requires authentication.", SPAlternateUrl.ContextUri);
					}
					SPUtility.SendAccessDeniedHeader(new UnauthorizedAccessException());
				}
				else if (flag5)
				{
					HttpCookie httpCookie = context.Request.Cookies[SPSecurity.CookieWssKeepSessionAuthenticated];
					HttpCookie httpCookie2 = context.Request.Cookies[SPSecurity.CookieWssKeepAuthenticated];
					if ((httpCookie != null && SPUtility.StsCompareStrings(httpCookie.Value, s_KeepSessionAuthenticatedCookieValue)) || (httpCookie2 != null && SPUtility.StsCompareStrings(httpCookie2.Value, s_KeepSessionAuthenticatedCookieValue) && !flag))
					{
						SPUtility.SendAccessDeniedHeader(new UnauthorizedAccessException());
					}
				}
			}
			else
			{
				if (flag5 && flag3)
				{
					HttpCookie httpCookie3 = context.Request.Cookies[SPSecurity.CookieWssKeepSessionAuthenticated];
					HttpCookie httpCookie4 = context.Request.Cookies[SPSecurity.CookieWssKeepAuthenticated];
					ULS.SendTraceTag(2373644u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "ExistingCookie is {0}", (httpCookie3 == null) ? "null" : httpCookie3.ToString());
					if (httpCookie3 == null)
					{
						HttpCookie httpCookie5 = new HttpCookie(SPSecurity.CookieWssKeepSessionAuthenticated, s_KeepSessionAuthenticatedCookieValue);
						if (context.Request.IsSecureConnection)
						{
							httpCookie5.Secure = true;
						}
						context.Response.Cookies.Add(httpCookie5);
						ULS.SendTraceTag(2373645u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "cookie is {0} added.", httpCookie5.ToString());
					}
					if (flag && httpCookie4 == null)
					{
						HttpCookie httpCookie6 = new HttpCookie(SPSecurity.CookieWssKeepAuthenticated, s_KeepSessionAuthenticatedCookieValue);
						if (context.Request.IsSecureConnection)
						{
							httpCookie6.Secure = true;
						}
						httpCookie6.Expires = DateTime.Now.AddMinutes(SPSecurity.CookieExpirationMinutes);
						context.Response.Cookies.Add(httpCookie6);
					}
				}
				if (s_isAdminWebApp && RequestPathIndex == PathIndex._admin && SPUtility.StsCompareStrings(context.Request.RequestType, "POST"))
				{
					SPUtility.ValidateFormDigest();
				}
				if (s_isUalEnabled)
				{
					try
					{
						ReportToUal(context);
					}
					catch (Exception)
					{
						s_isUalEnabled = false;
					}
				}
			}
			string text3 = context.Request.PathInfo.ToLower();
			string queryString = context.Request.ServerVariables["QUERY_STRING"];
			bool flag7 = SPUtilityInternal.StsBinaryCompareIndexOf(text2, "/_vti_bin/cellstorage.svc") != -1 || (SPUtilityInternal.StsBinaryCompareIndexOf(text2, "/_vti_bin/cellstorage.https.svc") != -1 && SPUtilityInternal.StsCompareStrings(text3, "/cellstorageservice"));
			bool flag8 = SPUtilityInternal.StsBinaryCompareIndexOf(text2, "/_vti_bin/cobalt.ashx") != -1;
			if (RequestPathIndex == PathIndex._vti_bin && (flag7 || flag8))
			{
				if (flag7)
				{
					switch (context.Request.LogonUserIdentity.AuthenticationType.ToUpper(CultureInfo.InvariantCulture))
					{
					case "NTLM":
						text3 += "ntlm";
						break;
					case "DIGEST":
						text3 += "digest";
						break;
					case "BASIC":
						text3 += "basic";
						break;
					}
				}
				string originalString = SPAlternateUrl.ContextUri.OriginalString;
				int num = -1;
				string rawUrl = context.Request.RawUrl;
				int num2 = -1;
				num = SPUtilityInternal.StsBinaryCompareIndexOf(originalString, "/_vti_bin/cellstorage.svc");
				num2 = SPUtilityInternal.StsBinaryCompareIndexOf(rawUrl, "/_vti_bin/cellstorage.svc");
				if (num == -1)
				{
					num = SPUtilityInternal.StsBinaryCompareIndexOf(originalString, "/_vti_bin/cellstorage.https.svc");
					num2 = SPUtilityInternal.StsBinaryCompareIndexOf(rawUrl, "/_vti_bin/cellstorage.https.svc");
				}
				if (num != -1)
				{
					string fullOrRelativeUrl = rawUrl.Substring(0, num2);
					string url = Utility.CanonicalizeFullOrRelativeUrl(fullOrRelativeUrl, includeQueryString: false);
					string urlFileName = SPUtility.GetUrlFileName(url);
					if (!string.IsNullOrEmpty(urlFileName) && urlFileName.IndexOf('.') != -1)
					{
						string fullOrRelativeUrl2 = originalString.Substring(0, num);
						string pageFullUrl = Utility.CanonicalizeFullOrRelativeUrl(fullOrRelativeUrl2, includeQueryString: false);
						string text4 = ((!(context.Request.Url.Scheme == "https")) ? originalString.Substring(num) : "/_vti_bin/cellstorage.https.svc");
						string webUrlFromPageUrl = SPWeb.GetWebUrlFromPageUrl(pageFullUrl);
						if (webUrlFromPageUrl != null)
						{
							StringBuilder stringBuilder = new StringBuilder(webUrlFromPageUrl);
							if (webUrlFromPageUrl.EndsWith("/") && text4.StartsWith("/"))
							{
								stringBuilder.Append(text4.Substring(1));
							}
							else
							{
								stringBuilder.Append(text4);
							}
							Uri contextUri3 = new Uri(stringBuilder.ToString());
							SPAlternateUrl.SetContextUri(contextUri3);
						}
					}
				}
				context.RewritePath(text2, text3, queryString);
			}
			if (RequestPathIndex == PathIndex._vti_bin && SPUtilityInternal.StsBinaryCompareIndexOf(text2, "/_vti_bin/BDCResolverPickerService.svc") != -1 && SPUtilityInternal.StsCompareStrings(text3, "/resolverpicker"))
			{
				switch (context.Request.LogonUserIdentity.AuthenticationType.ToUpper(CultureInfo.InvariantCulture))
				{
				case "NTLM":
					text3 += "ntlm";
					break;
				case "DIGEST":
					text3 += "digest";
					break;
				case "BASIC":
					text3 += "basic";
					break;
				}
				GetContextWeb(context);
				context.RewritePath(text2, text3, queryString);
			}
			if (RequestPathIndex == PathIndex._vti_bin && (text2.EndsWith(".svc", StringComparison.Ordinal) || text2.EndsWith(".svc/", StringComparison.Ordinal)) && !"/mex".Equals(text3, StringComparison.OrdinalIgnoreCase) && ShouldRewritePathInfoUsingAuthScheme(text2, context.Request.PhysicalPath))
			{
				text3 = context.Request.PathInfo;
				bool flag9 = false;
				System.Web.HttpContext.Current.Items["Microsoft.SharePoint.Linq.DataService.OriginalPathAndQuery"] = System.Web.HttpContext.Current.Request.Url.PathAndQuery;
				if (SPSecurity.AuthenticationMode == AuthenticationMode.Windows)
				{
					string authenticationType = context.Request.LogonUserIdentity.AuthenticationType;
					if (string.IsNullOrEmpty(authenticationType))
					{
						text3 = "/anonymous" + text3;
						flag9 = true;
					}
					else
					{
						switch (authenticationType.ToUpperInvariant())
						{
						case "NTLM":
							text3 = "/ntlm" + text3;
							flag9 = true;
							break;
						case "DIGEST":
							text3 = "/digest" + text3;
							flag9 = true;
							break;
						case "BASIC":
							text3 = "/basic" + text3;
							flag9 = true;
							break;
						case "NEGOTIATE":
							text3 = "/negotiate" + text3;
							flag9 = true;
							break;
						}
					}
				}
				if (text2.EndsWith("listdata.svc", StringComparison.OrdinalIgnoreCase) && !text3.EndsWith("/"))
				{
					text3 += "/";
					flag9 = true;
				}
				if (flag9)
				{
					context.RewritePath(text2, text3, queryString);
				}
			}
		}
		if (ULS.ShouldTrace(ULSCat.msoulscat_ULS_Correlation, ULSTraceLevel.Verbose))
		{
			string name = context.User.Identity.Name;
			if (!string.IsNullOrEmpty(name))
			{
				ULS.CorrelationAdd("User", name);
			}
		}
		RestoreOriginalPath();
		ULS.SendTraceTag(5595617u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.PostAuthenticateRequestHandler End");
	}

	private static bool IsReadRequest(System.Web.HttpRequest request)
	{
		return request.RequestType.Equals("GET");
	}

	private static int GetRetryAfterInterval()
	{
		return RandomNumberGenerator.Next(120, 240);
	}

	private static bool ShouldRewritePathInfoUsingAuthScheme(string requestVirtualPath, string physicalPath)
	{
		bool ret = false;
		if (!s_rewritePathInfoUsingAuthSchemeCache.TryGetValue(requestVirtualPath, out ret))
		{
			Microsoft.SharePoint.Utilities.SecurityContext.RunAsProcess(delegate
			{
				if (physicalPath.EndsWith("\\", StringComparison.Ordinal))
				{
					physicalPath = physicalPath.Substring(0, physicalPath.Length - 1);
				}
				if (File.Exists(physicalPath))
				{
					try
					{
						string input = File.ReadAllText(physicalPath);
						Match match = Regex.Match(input, "<%\\s*@\\s*ServiceHost\\s+[^%\\>]*Factory\\s*=\\s*\"(?<factorytype>[^%\\>\"]+)\"[^%\\>]*%>", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);
						if (match != null && match.Success)
						{
							string value = match.Groups["factorytype"].Value;
							if (!string.IsNullOrEmpty(value))
							{
								Type type = Type.GetType(value);
								if (type != null)
								{
									ServiceFactoryUsingAuthSchemeInEndpointAddressAttribute serviceFactoryUsingAuthSchemeInEndpointAddressAttribute = (ServiceFactoryUsingAuthSchemeInEndpointAddressAttribute)Attribute.GetCustomAttribute(type, typeof(ServiceFactoryUsingAuthSchemeInEndpointAddressAttribute), inherit: true);
									if (serviceFactoryUsingAuthSchemeInEndpointAddressAttribute != null)
									{
										ret = serviceFactoryUsingAuthSchemeInEndpointAddressAttribute.UsingAuthSchemeInEndpointAddress;
									}
								}
								else
								{
									ULS.SendTraceTag(1719154541u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "Cannot load type for factory of service at {0} whose factory type is {1}.", requestVirtualPath, value);
								}
							}
						}
						else
						{
							ULS.SendTraceTag(1719154542u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "Cannot find factory type for service at {0}", requestVirtualPath);
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1719154543u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.High, "Application error when check service at {0}, Error={1}", requestVirtualPath, ex.ToString());
					}
				}
			});
			ULS.SendTraceTag(1719154544u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "Service at {0} implemented interface IServiceFactoryUsingAuthSchemeInEndpointAddress: {1}", requestVirtualPath, ret);
			s_rewritePathInfoUsingAuthSchemeCache[requestVirtualPath] = ret;
		}
		return ret;
	}

	private void PostAuthorizeRequestHandler(object oSender, EventArgs ea)
	{
		ULS.SendTraceTag(5595618u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.PostAuthorizeRequestHandler Begin");
		if (!_isAnonymousStaticRequest)
		{
			if (_originalPathRestored)
			{
				RewritePath(System.Web.HttpContext.Current, _newPath);
				_originalPathRestored = false;
			}
			ULS.SendTraceTag(5595619u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Verbose, "SPRequestModule.PostAuthorizeRequestHandler End");
		}
	}

	private void ErrorHandler(HttpApplication app, bool errorIsOnErrorPage)
	{
		System.Web.HttpContext context = app.Context;
		Page page = ((context == null) ? null : (context.Handler as Page));
		if (context == null)
		{
			return;
		}
		Exception ex = context.Error;
		if (ex == null)
		{
			ex = SPThreadContext.Items["Recover_ErrorMessage"] as Exception;
			if (ex == null)
			{
				return;
			}
			SPThreadContext.Items["Recover_ErrorMessage"] = null;
		}
		if (ex is SPException)
		{
			int errorCode = ((SPException)ex).ErrorCode;
			if (errorCode == -2130575241 || errorCode == -2130575247)
			{
				SPUtilityInternal.Send403(context);
				return;
			}
		}
		if (ex is SecurityException || ex is PolicyException)
		{
			ULSEvent.eventULS6615.Send(ex.Message);
			context.Items["SLAPIErrorCallStack"] = ex.StackTrace;
		}
		else if (ex.InnerException is SecurityException || ex.InnerException is PolicyException)
		{
			ULSEvent.eventULS6616.Send(ex.InnerException.Message);
			context.Items["SLAPIErrorCallStack"] = ex.InnerException.StackTrace;
		}
		else
		{
			Exception ex2 = ex;
			while (ex2.InnerException != null)
			{
				ex2 = ex2.InnerException;
			}
			string text = ex2.GetType().FullName + ": " + SPException.RemoveNativeStackMessage(ex2.Message) + "\n";
			for (Exception ex3 = ex; ex3 != null; ex3 = ex3.InnerException)
			{
				if (ex3 is SPException ex4)
				{
					if (ex4.NativeStackTrace != null)
					{
						text += ex4.NativeStackTrace;
						text += "[Managed code transition]\n";
					}
					break;
				}
			}
			text += ex2.StackTrace;
			context.Items["SLAPIErrorCallStack"] = text;
			if (ex.InnerException is SPQueryThrottledException)
			{
				ULS.SendTraceTag(1714959978u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.High, "{0}", text);
			}
			else
			{
				SPReliabilityMonitorBase.WriteFailureTag(8233936u, "The HttpApplication failed so log a failure for this request");
				ULS.SendTraceTag(1953194357u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Unexpected, "{0}", text);
			}
		}
		bool flag = false;
		try
		{
			flag = SafeModeSettings.SafeModeDefaults.CallStack;
			System.Web.HttpRequest request = context.Request;
			if (request != null && request.CurrentExecutionFilePath != null)
			{
				string str = request.CurrentExecutionFilePath.ToUpperInvariant();
				if (SPUtilityInternal.StsBinaryCompareIndexOf(str, "XLVIEWER.ASPX") != -1)
				{
					flag = false;
				}
			}
		}
		catch
		{
		}
		if (flag)
		{
			return;
		}
		string linkUrl = null;
		bool flag2 = false;
		string text2 = null;
		Exception ex5 = ex;
		WebPartException ex6 = null;
		while (ex5.InnerException != null)
		{
			ex5 = ex5.InnerException;
			if (ex5 is WebPartException)
			{
				ex6 = ex5 as WebPartException;
			}
		}
		string genericErrorText = ((!s_isAdminWebApp || RequestPathIndex != PathIndex._admin) ? null : ex5.Message);
		string text3 = SPUtility.GetErrorMessageFromException(ex, renderForEdit: false, genericErrorText, out var exceptionUsedForMessage);
		try
		{
			if (exceptionUsedForMessage is SPException ex7 && (ex7.ErrorCode == -2130239147 || ex7.ErrorCode == -2130245277 || ex7.ErrorCode == -2130575282 || ex7.ErrorCode == -2147023080))
			{
				text3 += "\n{0}";
			}
		}
		catch (Exception)
		{
		}
		if (!_exclusion && _SPRequestModuleData != null && _SPRequestModuleData.DynamicWebPartsLoaded)
		{
			if (ex6 != null)
			{
				flag2 = true;
				text2 = ex6.WebPartTypeName;
			}
			else if (exceptionUsedForMessage is MaxZonePartsExceededException)
			{
				flag2 = true;
			}
			else if (IsWebPartOnExceptionStack(ex5))
			{
				flag2 = true;
			}
			if (flag2)
			{
				SPWeb sPWeb = null;
				try
				{
					sPWeb = SPControl.GetContextWeb(context);
				}
				catch
				{
				}
				if (sPWeb != null)
				{
					linkUrl = GetContentsPageUrl(context, sPWeb, includeQueryString: true, GetPageViewForContentsPage(context));
					if (text2 != null)
					{
						text3 = SPResource.GetString("SpecificWebPartError", text2, text3);
					}
				}
				else
				{
					flag2 = false;
				}
			}
		}
		if (page != null && page.IsCallback)
		{
			context.Response.Clear();
			context.ClearError();
			context.Response.Output.Write(" <div class=\"ms-error\">" + SPEncode.HtmlEncode(text3) + "</div>");
			context.Response.End();
			return;
		}
		if (page != null && ScriptManager.GetCurrent(page) != null && ScriptManager.GetCurrent(page).IsInAsyncPostBack)
		{
			if (context.Items.Contains("TenantAdmin.ErrorMessage"))
			{
				text3 += context.Items["TenantAdmin.ErrorMessage"].ToString();
			}
			ScriptManager current = ScriptManager.GetCurrent(page);
			current.AsyncPostBackErrorMessage = text3;
			context.Items["System.Web.UI.PageRequestManager:AsyncPostBackErrorMessage"] = text3;
			return;
		}
		HandleAccessDenied(ex5);
		if (_moduleIntanceInitialized && !errorIsOnErrorPage)
		{
			if (exceptionUsedForMessage is ViewStateException)
			{
				SPUtility.TransferToErrorPage(text3 + "\n\n{0}", SPResource.GetString("RefreshPage"), context.Request.Url.GetComponents(UriComponents.PathAndQuery, UriFormat.Unescaped));
				return;
			}
			if (flag2)
			{
				text3 = text3 + "\n\n" + SPResource.GetString("MaintenancePageDescription");
				SPUtility.TransferToErrorPage(text3, SPResource.GetString("MaintenancePageLinkText"), linkUrl);
				return;
			}
			if (exceptionUsedForMessage is SPException { ErrorCode: var errorCode2 })
			{
				switch (errorCode2)
				{
				case -2130575296:
				case -2130575295:
				case -2130575273:
				case -2130575272:
				case -2130575271:
				case -2130575270:
				case -2130575199:
				case -2130575160:
					SetupAdditionalHelpLink(app.Context, "FormulaSyntaxHelpLinkText", "WSSEndUser_FormulaSyntaxError");
					break;
				case -2147023080:
				case -2130575282:
				case -2130245277:
				case -2130239147:
				{
					string linkText = null;
					string linkUrl2 = null;
					try
					{
						SetupNotificationWorkItem(app.Context);
						SPContext context2 = SPContext.GetContext(context);
						if (context2 != null)
						{
							SPWeb web = context2.Web;
							if (web != null)
							{
								linkUrl2 = web.Url + "/" + SPUtility.GetLayoutsFolder(web) + "/RecycleBin.aspx";
								linkText = SPResource.GetString("SPOverQuotaErrorPageLink");
							}
						}
					}
					catch (Exception)
					{
					}
					try
					{
						SPUtility.TransferToErrorPage(text3, linkText, linkUrl2);
						return;
					}
					catch
					{
						return;
					}
				}
				}
			}
			try
			{
				SPUtility.TransferToErrorPage(text3);
				return;
			}
			catch
			{
				return;
			}
		}
		try
		{
			app.Response.Clear();
			app.Context.ClearError();
			SPHttpUtility.HtmlEncode(text3, app.Response.Output);
			app.Response.ContentType = "text/html";
		}
		finally
		{
			app.CompleteRequest();
		}
	}

	private void PostLogRequestHandler(object oSender, EventArgs ea)
	{
		ULS.SendTraceTag(5595648u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.PostLogRequestHandler Begin");
		if (!_isAnonymousStaticRequest)
		{
			if (AuthenticationMode.Forms == SPSecurity.AuthenticationMode && System.Web.HttpContext.Current.Response.StatusCode == 401)
			{
				RestoreOriginalPath();
			}
			ULS.SendTraceTag(5595649u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.PostLogRequestHandler End");
		}
	}

	private void EndRequestHandler(object oSender, EventArgs ea)
	{
		SPRequestUsageMonitoredScope sPRequestUsageMonitoredScope = null;
		ULS.SendTraceTag(5595650u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.EndRequestHandler Begin");
		System.Web.HttpContext httpContext = null;
		long num = -1L;
		long num2 = -1L;
		try
		{
			PreSendRequestHeaders(oSender, ea);
			ULS.FlushMicroTrace();
			if (_isPingRequest || (_isAnonymousStaticRequest && !_isRequestManagementRequest))
			{
				return;
			}
			HttpApplication httpApplication = oSender as HttpApplication;
			httpContext = httpApplication?.Context;
			using (new SPMonitoredScope("EndRequestHandler SharePointEndRequest", 500u, new SPSqlQueryCounter(0)))
			{
				if (httpApplication is SPHttpApplication sPHttpApplication)
				{
					sPHttpApplication.FireEndEvents(oSender, ea);
				}
			}
			try
			{
				try
				{
					LogRequestUsage(httpContext);
					sPRequestUsageMonitoredScope = GetRequestScope(httpContext, out var _);
					if (sPRequestUsageMonitoredScope != null)
					{
						ISPScopedPerformanceMonitor monitor = sPRequestUsageMonitoredScope.GetMonitor<SPExecutionTimeCounter>();
						if (monitor != null)
						{
							num = Convert.ToInt64(monitor.Value, CultureInfo.InvariantCulture);
						}
						num2 = sPRequestUsageMonitoredScope.IisLatency;
					}
					if (httpContext != null && httpContext.Request != null && httpContext.User != null && httpContext.User.Identity != null && httpContext.User.Identity.IsAuthenticated && !string.IsNullOrEmpty(SPCurrentUsernameMonitor.GetCurrentUserName()))
					{
						ULS.SendTraceTag(4048154u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Verbose, "This request is eligible for user engagement data");
						SPUserEngagement.WriteLog("AuthenticatedRequest");
						ULS.SendTraceTag(4048155u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Verbose, "Base user engagement request logged");
					}
					else
					{
						ULS.SendTraceTag(4048156u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Verbose, "This request is not eligible for user engagement data");
					}
				}
				catch (ThreadAbortException ex)
				{
					ULS.SendTraceTag(2123598u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "ERROR: An exception was thrown during SPRequestModule.EndRequestHandler while collecting usage data.   Exception data: {0}\nInner exception data: {1}", ex.ToString(), (ex.InnerException == null) ? "null" : ex.InnerException.ToString());
				}
				catch
				{
				}
				CheckFlightMonitor();
				httpContext.Items[typeof(SPRequestModuleData)] = null;
				SPSecurity.ClearApplicationPrincipal(freeContextSite: false);
				if (httpContext != null)
				{
					SPGlobal.ForceDehydrateHttpContextWorkflows(httpContext);
					CleanCachedVariantConfigSnapshots(httpContext);
				}
			}
			catch (Exception ex2)
			{
				try
				{
					ULS.SendTraceTag(960000631u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "{0}", "ERROR: An exception was thrown during SPRequestModule.EndRequestHandler.   Exception data: " + ex2.ToString());
				}
				catch
				{
				}
			}
		}
		finally
		{
			_SPRequestModuleData = null;
			_exclusion = false;
			RequestPathIndex = PathIndex.Other;
			_newPath = null;
			_originalPathRestored = false;
			_isMobileRequest = false;
			_isRequestManagementRequest = false;
			_isPingRequest = false;
			try
			{
				SPRequestPendingDisposableObjectManager.DisposePendingDisposableObjects();
				using (new SPMonitoredScope("EndRequestHandler SPRequest Disposal", 500u, new SPSqlQueryCounter(0)))
				{
					SPRequestManager.ForceDisposal();
				}
				SPRequestsProfiler.Local.RequestEnd();
				if (httpContext != null)
				{
					System.Web.HttpResponse response = httpContext.Response;
					if (response != null && httpContext.Items["no-additional-http-header-at-end-request"] == null)
					{
						try
						{
							if (num >= 0)
							{
								response.AddHeader("SPRequestDuration", num.ToString(CultureInfo.InvariantCulture));
							}
							if (num2 >= 0)
							{
								response.AddHeader("SPIisLatency", num2.ToString(CultureInfo.InvariantCulture));
							}
						}
						catch
						{
						}
					}
				}
				if (sPRequestUsageMonitoredScope == null)
				{
					sPRequestUsageMonitoredScope = SPRequestUsageMonitoredScope.Local;
				}
				sPRequestUsageMonitoredScope?.Dispose();
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(7889361u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "ERROR: An exception happened when disposing SPRequest and SPRequestUsageMonitoredScope objects. Exception: {0}", ex3.ToString());
			}
			if (_aggregateResourceTally != null)
			{
				_aggregateResourceTally.Dispose();
				_aggregateResourceTally = null;
			}
			ULS.SendTraceTag(5595651u, ULSCat.msoulscat_WSS_AspRuntime, ULSTraceLevel.Medium, "SPRequestModule.EndRequestHandler End");
			foreach (string key in s_FirstChanceExceptionCount.Keys)
			{
				if (s_FirstChanceExceptionCount.ContainsKey(key) && s_FirstChanceExceptionCount[key] > c_TooManyExceptionsThreshold)
				{
					s_FirstChanceExceptionCount.TryRemove(key, out var value);
					ULS.SendTraceTag(7164057u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.High, "Detected intensive exceptions: count={0}, {1}", value, key);
				}
			}
			using (new SPMonitoredScope("SPRequestModule.ULS.TraceCacheFlush", 10u))
			{
				ULS.TraceCacheFlush();
			}
			ULS.UnMarkNeedFlushTraceCacheOnError();
			ULS.TurnOffThreadCache();
		}
	}

	private static void CheckFlightMonitor()
	{
		try
		{
			if (!SPGlobal.IsSPO)
			{
				return;
			}
			s_requestCount = ++s_requestCount % 10;
			if (s_requestCount == 0)
			{
				if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AlwaysOnFeature))
				{
					ULSEvent.eventAlwaysOnFeatureOff.Send(FlightHelper.GetCurrentAppDomain());
				}
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AlwaysOffFeature))
				{
					ULSEvent.eventAlwaysOffFeatureOn.Send(FlightHelper.GetCurrentAppDomain());
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6337288u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Unexpected, "Exception when checking flight monitors. Message: {0}\tStackTrace: {1}", ex.Message, ex.StackTrace);
		}
	}

	private static void CleanCachedVariantConfigSnapshots(System.Web.HttpContext context)
	{
		if (context == null || context.Items == null)
		{
			ULS.SendTraceTag(6825683u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "No HttpContext object or items to clean");
			return;
		}
		IDictionary items = context.Items;
		if (items.Contains("VCSNAPSHOT"))
		{
			items.Remove("VCSNAPSHOT");
			ULS.SendTraceTag(6825684u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "The default variant configuration snapshot was cleaned from HttpContext items cache");
		}
		if (items.Contains("VCNOCULTURESNAPSHOT"))
		{
			items.Remove("VCNOCULTURESNAPSHOT");
			ULS.SendTraceTag(6825685u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "The variant configuration snapshot without culture was cleaned from HttpContext items cache");
		}
	}

	private static void ReportToUal(System.Web.HttpContext context)
	{
		if (!s_isUalEnabled || context == null || context.User == null || context.User.Identity == null)
		{
			return;
		}
		string name = context.User.Identity.Name;
		if (string.IsNullOrEmpty(name))
		{
			return;
		}
		if (!s_isUalStarted)
		{
			SPFarm local = SPFarm.Local;
			StartUALReporting(local);
			if (!s_isUalEnabled)
			{
				return;
			}
		}
		SPOneTimeUserLogger sPOneTimeUserLogger = s_ualLoggedUsers.Get(name);
		if (sPOneTimeUserLogger != null)
		{
			sPOneTimeUserLogger.Log(context, name);
			return;
		}
		ULS.SendTraceTag(1425997u, ULSCat.msoulscat_WSS_Usage, ULSTraceLevel.Verbose, "Unable to log license information for user '{0}' to UAL.", name);
	}

	private static void StartUALReporting(SPFarm contextFarm)
	{
		lock (s_ualStartLock)
		{
			if (!s_isUalEnabled || s_isUalStarted)
			{
				return;
			}
			List<Guid> list = new List<Guid>();
			foreach (KeyValuePair<string, UserLicenseInfo> item in contextFarm.UserLicensableEntityMappingManager.UserLicenseInformation)
			{
				list.Add(item.Value.Id);
			}
			object pvarRoleIds = list.ToArray();
			using (SPRequestAny sPRequestAny = SPFarm.RequestAny)
			{
				if (!sPRequestAny.Request.StartUALReporting(ref pvarRoleIds))
				{
					s_isUalEnabled = false;
					return;
				}
			}
			s_isUalStarted = true;
		}
	}

	private static void InitSitePropertiesFromSiteMap(SPRequestUsageEntry requestEntry)
	{
		Uri requestUri = SPAlternateUrl.ContextUri;
		string appHostHeaderRedirectDomain = null;
		string appSiteDomainPrefix = null;
		string subscriptionName = null;
		string appSiteDomainId = null;
		SPSite.LookupSiteInfo(SPFarm.Local, contextSite: true, swapSchemeForPathBasedSites: false, ref requestUri, out var _, out var applicationId, out var _, out var siteId, out var siteSubscriptionId, out var _, out var _, out var _, out var _, out appHostHeaderRedirectDomain, out appSiteDomainPrefix, out subscriptionName, out appSiteDomainId, out var _);
		requestEntry.WebApplicationId = applicationId;
		requestEntry.SiteSubscriptionId = siteSubscriptionId;
		requestEntry.SiteId = siteId;
	}

	private void LogRequestUsage(System.Web.HttpContext context)
	{
		System.Web.HttpRequest request = null;
		System.Web.HttpResponse httpResponse = null;
		if (context != null)
		{
			request = context.Request;
			httpResponse = context.Response;
			if (request != null && httpResponse != null)
			{
				string text = request.Url.ToString();
				if (text != null)
				{
					text = Uri.EscapeUriString(text);
				}
				ULS.SendTraceTag(3765392u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "Sending HTTP response {0} for HTTP request {1} to {2}", httpResponse.StatusCode, request.RequestType, text);
			}
		}
		SPRequestUsageMonitoredScope requestScope = GetRequestScope(context, out request);
		if (requestScope == null || request == null || httpResponse == null)
		{
			return;
		}
		SPUsageManager local = SPUsageManager.Local;
		if (local == null || !local.LoggingEnabled || (local.FilteringEnabled && !IsLoggingRequest(context)))
		{
			return;
		}
		using (new SPMonitoredScope("LogRequestUsage", 500u, new SPSqlQueryCounter(1)))
		{
			SPRequestUsageEntry sPRequestUsageEntry = new SPRequestUsageEntry();
			Uri contextUri = SPAlternateUrl.ContextUri;
			Uri uri = new Uri(contextUri, request.RawUrl);
			if (!SPUtilityInternal.StsContains(uri.AbsolutePath, "/_vti_bin/wopi.ashx"))
			{
				sPRequestUsageEntry.QueryString = ((uri != null) ? uri.Query : request.ServerVariables["QUERY_STRING"]);
				sPRequestUsageEntry.QueryString = SPShareByLinkHelper.SanitizeGuestAccessQueryString(sPRequestUsageEntry.QueryString);
			}
			if (request.UrlReferrer != null)
			{
				sPRequestUsageEntry.ReferrerUrl = request.UrlReferrer.GetLeftPart(UriPartial.Path);
				sPRequestUsageEntry.ReferrerQueryString = request.UrlReferrer.Query;
			}
			sPRequestUsageEntry.RequestType = ((request.RequestType == null) ? string.Empty : request.RequestType);
			sPRequestUsageEntry.UserAgent = request.UserAgent;
			sPRequestUsageEntry.User = ((SPUtility.IsUserAnonymous && !_isRequestManagementRequest) ? GetUsageIdCookie(context) : null);
			if (string.Compare(request.Browser.Type, "Desktop", ignoreCase: true, CultureInfo.InvariantCulture) == 0)
			{
				sPRequestUsageEntry.Browser = "Safari";
			}
			else
			{
				sPRequestUsageEntry.Browser = ((request.Browser != null) ? request.Browser.Type : null);
			}
			sPRequestUsageEntry.SessionId = SPThreadContext.Items["HttpSessionState.SessionID"] as string;
			sPRequestUsageEntry.HttpStatus = (short)httpResponse.StatusCode;
			sPRequestUsageEntry.BytesSent = (int)((_SPRequestModuleData != null) ? _SPRequestModuleData.Bytes : 0);
			string text2 = httpResponse.Headers["X-SharePointHealthScore"];
			if (text2 != null && short.TryParse(text2, out var result))
			{
				sPRequestUsageEntry.HealthScore = result;
			}
			SPWeb sPWeb = SPControl.TryGetContextWeb(context);
			SPSite sPSite = sPWeb?.Site;
			string text3 = null;
			string text4 = null;
			string text5 = null;
			string text6 = null;
			string text7 = null;
			bool flag = contextUri.AbsolutePath != null && contextUri.AbsolutePath.IndexOf("cellstorage", StringComparison.InvariantCultureIgnoreCase) > 0;
			if (sPSite != null && !flag)
			{
				sPRequestUsageEntry.WebApplicationId = ((sPSite.WebApplication != null) ? sPSite.WebApplication.Id : Guid.Empty);
				sPRequestUsageEntry.SiteSubscriptionId = ((sPSite.SiteSubscription != null) ? ((Guid)sPSite.SiteSubscription.Id) : Guid.Empty);
				sPRequestUsageEntry.SiteId = sPSite.ID;
				sPRequestUsageEntry.WebId = sPWeb.ID;
				sPRequestUsageEntry.MUIEnabled = sPWeb.IsMultilingual;
				sPRequestUsageEntry.WebCulture = sPWeb.UICulture.LCID;
				sPRequestUsageEntry.UICulture = CultureInfo.CurrentUICulture.LCID;
				sPRequestUsageEntry.SQLAzureContentDatabase = sPSite.ContentDatabase.IsSqlAzure;
				sPRequestUsageEntry.ContentDatabase = sPSite.ContentDatabase.Name;
				text3 = sPSite.ServerUrl.ToLowerInvariant();
				text4 = sPWeb.ServerRelativeUrl;
				text5 = sPSite.ServerRelativeUrl;
				if (text4 != null && text5 != null && text4.Length >= text5.Length)
				{
					text6 = text4.Substring(text5.Length, text4.Length - text5.Length);
				}
				if (sPWeb.DefaultUrl != null && sPWeb.Url != null && sPWeb.DefaultUrl.Length >= sPWeb.Url.Length)
				{
					int num = sPWeb.DefaultUrl.IndexOf('?');
					text7 = ((num < sPWeb.Url.Length) ? sPWeb.DefaultUrl.Substring(sPWeb.Url.Length) : sPWeb.DefaultUrl.Substring(sPWeb.Url.Length, num - sPWeb.Url.Length));
				}
				SPContext context2 = SPContext.GetContext(context);
				if (context2 != null && context2.IsContentTypeCached)
				{
					sPRequestUsageEntry.ContentTypeId = context2.ContentType.Id.ToString();
				}
				if (context2 != null && context2.IsListItemCached)
				{
					sPRequestUsageEntry.Title = UsageRequestTitle(context2);
				}
			}
			else
			{
				InitSitePropertiesFromSiteMap(sPRequestUsageEntry);
				text3 = ((uri != null) ? uri.GetLeftPart(UriPartial.Authority) : null);
				text7 = ((uri != null) ? uri.AbsolutePath : null);
			}
			sPRequestUsageEntry.ServerUrl = (string.IsNullOrEmpty(text3) ? text3 : text3.ToLowerInvariant());
			sPRequestUsageEntry.SiteUrl = (string.IsNullOrEmpty(text5) ? text5 : text5.ToLowerInvariant());
			sPRequestUsageEntry.WebUrl = (string.IsNullOrEmpty(text6) ? text6 : text6.ToLowerInvariant());
			sPRequestUsageEntry.DocNameAndPath = (string.IsNullOrEmpty(text7) ? "/" : text7);
			if (context.Items.Contains("CobaltRequestUsageData") && context.Items["CobaltRequestUsageData"] is CobaltRequestUsageData cobaltRequestUsageData)
			{
				sPRequestUsageEntry.VirtualDocNameAndPath = cobaltRequestUsageData.DocumentPath;
				sPRequestUsageEntry.ClientCorrelationId = cobaltRequestUsageData.ClientCorrelationId;
				sPRequestUsageEntry.OriginalFileSize = cobaltRequestUsageData.OriginalFileSize;
				sPRequestUsageEntry.FinalFileSize = cobaltRequestUsageData.FinalFileSize;
				sPRequestUsageEntry.EventName = cobaltRequestUsageData.EventName;
				sPRequestUsageEntry.RoundtripMilliseconds = cobaltRequestUsageData.RoundtripMilliseconds;
				sPRequestUsageEntry.CobaltTelemetry = cobaltRequestUsageData.CobaltTelemetry;
				sPRequestUsageEntry.CobaltContentRequestResult = cobaltRequestUsageData.ContentRequestResult;
				if (cobaltRequestUsageData.ClientScenarioFlags.HasValue)
				{
					sPRequestUsageEntry.CobaltClientScenarioInfo = (int)cobaltRequestUsageData.ClientScenarioFlags.Value;
				}
			}
			IClaimsIdentity claimsIdentity = null;
			if (Thread.CurrentPrincipal != null && Thread.CurrentPrincipal.Identity is IClaimsIdentity claimsIdentity2)
			{
				if (claimsIdentity2.IsAuthenticated && !string.IsNullOrEmpty(claimsIdentity2.Name))
				{
					sPRequestUsageEntry.UserKey = SPUtility.GetFullUserKeyFromIdentityNoThrow(claimsIdentity2);
				}
				else
				{
					ULS.SendTraceTag(5006752u, ULSCat.msoulscat_WSS_Usage, ULSTraceLevel.Medium, "Anonymous user in request usage.");
					sPRequestUsageEntry.UserKey = "anonymous";
				}
			}
			else
			{
				string text8 = (sPRequestUsageEntry.UserKey = SPUtility.GetFullUserKeyFromWebNoThrow(System.Web.HttpContext.Current));
				if (text8 != null)
				{
					ULS.SendTraceTag(5006753u, ULSCat.msoulscat_WSS_Usage, ULSTraceLevel.Medium, "Setting user key from web in request usage.");
				}
				else
				{
					ULS.SendTraceTag(5006754u, ULSCat.msoulscat_WSS_Usage, ULSTraceLevel.Medium, "No user key for user in request usage.");
					sPRequestUsageEntry.UserKey = null;
				}
			}
			sPRequestUsageEntry.ClientTag = SPUtility.GetUsageEntryClientTag(context);
			SPAppRequestContext sPAppRequestContext = SPAppRequestContext.PeekCurrent();
			if (sPAppRequestContext != null && SPServiceContext.Current != null)
			{
				sPRequestUsageEntry.AppId = sPAppRequestContext.AppIdentifier;
				sPRequestUsageEntry.AppTitle = sPAppRequestContext.GetAppPrincipalInfo(SPServiceContext.Current).Title;
			}
			if (context.Items.Contains("Microsoft.SharePoint.Client.RequestId"))
			{
				sPRequestUsageEntry.RequestId = (Guid)context.Items["Microsoft.SharePoint.Client.RequestId"];
			}
			sPRequestUsageEntry.ClientSvcCall = (short)DetermineClientSvcCallType(context);
			sPRequestUsageEntry.EdgeEnvironment = request.Headers["x-fd-edgeenvironment"];
			Guid result2 = Guid.Empty;
			Guid.TryParse(request.Headers["x-fd-eventid"], out result2);
			sPRequestUsageEntry.EdgeEventId = result2;
			if (DarkDeploymentUtility.IsFeatureEnabled(ExpFeatureId.PerfNetworkTelemetry, null, null))
			{
				if (context.Items["PerfNetInfo"] != null)
				{
					HttpOutputInspectionStream httpOutputInspectionStream = (HttpOutputInspectionStream)context.Response.Filter;
					sPRequestUsageEntry.FirstByteMilliseconds = httpOutputInspectionStream.FirstBytesMilliseconds;
					sPRequestUsageEntry.LastByteMilliseconds = httpOutputInspectionStream.LastBytesMilliseconds;
				}
				sPRequestUsageEntry.ReqContentLength = context.Request.ContentLength;
			}
			LogOverrideUsageData(context, sPRequestUsageEntry);
			requestScope.CollectUsageData(sPRequestUsageEntry);
			ULS.SendTraceTag(1680894258u, ULSCat.msoulscat_WSS_Usage, ULSTraceLevel.Verbose, "Successfully added requestUsageEntry to CollectUsageData with url {0}", uri.OriginalString);
		}
	}

	private void LogExtendedRequestUsage(System.Web.HttpContext context, SPRequestUsageEntry requestEntry)
	{
		if (SPFarm.CheckFlag(ServerDebugFlags.DisableLoggingExtendedRequestUsage) || !SPContext.IsCurrentContextInitialized)
		{
			return;
		}
		try
		{
			ExtendedRequestUsageEvent extendedRequestUsageEvent = new ExtendedRequestUsageEvent(context);
			extendedRequestUsageEvent.RequestId = requestEntry.RequestId;
			InstrumentationManager.LogToStream(extendedRequestUsageEvent);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6174236u, ULSCat.msoulscat_WSS_Usage, ULSTraceLevel.Unexpected, "Error in SPRequestModule.LogExtendedRequestUsage(...) Error message: {0}", ex);
		}
	}

	private SPRequestUsageMonitoredScope GetRequestScope(System.Web.HttpContext context, out System.Web.HttpRequest request)
	{
		request = context?.Request;
		if (context == null || request == null)
		{
			return null;
		}
		SPMonitoredScope sPMonitoredScope = SPMonitoredScope.Current;
		SPRequestUsageMonitoredScope result = null;
		while (sPMonitoredScope != null && (result = sPMonitoredScope as SPRequestUsageMonitoredScope) == null)
		{
			sPMonitoredScope = sPMonitoredScope.Parent;
		}
		return result;
	}

	internal static string GetUsageIdCookie(System.Web.HttpContext context)
	{
		try
		{
			SPWebApplication sPWebApplication = SPWebApplication.Lookup(SPAlternateUrl.ContextUri, fallbackToHttpContext: true);
			if (sPWebApplication != null && sPWebApplication.AllowAnalyticsCookieForAnonymousUsers)
			{
				HttpCookie httpCookie = context.Request.Cookies.Get("SPUsageId");
				if (httpCookie == null)
				{
					httpCookie = new HttpCookie("SPUsageId");
					if (context.Request.IsSecureConnection)
					{
						httpCookie.Secure = true;
					}
					httpCookie.Value = Guid.NewGuid().ToString("D");
					httpCookie.Expires = DateTime.Now.AddDays(14.0);
					httpCookie.HttpOnly = true;
					SPUtility.MarkCookieAsShareable(httpCookie, isShareable: true);
					context.Response.Cookies.Add(httpCookie);
				}
				return httpCookie.Value;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2155416u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "{0}", ex.Message);
		}
		return null;
	}

	private static void LogOverrideUsageData(System.Web.HttpContext context, SPRequestUsageEntry requestEntry)
	{
		if (context.Items.Contains("UsageEventUrl"))
		{
			string itemId = (string)context.Items["UsageEventUrl"];
			SPAnalyticsUsageEntry sPAnalyticsUsageEntry = new SPAnalyticsUsageEntry(1, itemId, requestEntry.SiteId, requestEntry.WebApplicationId, requestEntry.SiteSubscriptionId);
			if (context.Items.Contains("UsageEventSite"))
			{
				sPAnalyticsUsageEntry.SiteId = (Guid)context.Items["UsageEventSite"];
			}
			if (context.Items.Contains("UsageEventWeb"))
			{
				sPAnalyticsUsageEntry.ScopeId = (Guid)context.Items["UsageEventWeb"];
			}
			else
			{
				sPAnalyticsUsageEntry.ScopeId = requestEntry.WebId;
			}
			SPAnalyticsUsageEntry.LogAnalyticsEvent(sPAnalyticsUsageEntry);
		}
	}

	private static void HandleMobilePageRequest(System.Web.HttpContext context)
	{
		string text = context.Request.FilePath;
		if (SPUtility.StsStartsWith(text, "/_layouts/") || SPUtility.StsStartsWith(text, "/_login/") || SPUtility.StsStartsWith(text, "/_forms/") || SPUtility.StsStartsWith(text, "/_trust/") || SPUtility.StsStartsWith(text, "/_vti_bin/") || SPUtility.StsStartsWith(text, "/_windows/"))
		{
			return;
		}
		bool flag = false;
		string text2 = string.Empty;
		string text3 = string.Empty;
		string fileName = Path.GetFileName(text);
		if (SPUtility.StsEndsWith(fileName, ".asmx") || SPUtility.StsEndsWith(fileName, ".svc") || SPUtility.StsEndsWith(fileName, ".dll") || SPUtility.StsEndsWith(fileName, ".ashx"))
		{
			return;
		}
		SPWeb contextWeb = GetContextWeb(context);
		if (string.IsNullOrEmpty(fileName) || fileName.IndexOf('.') == -1)
		{
			string value = "/";
			if (text.EndsWith(value, StringComparison.Ordinal))
			{
				text = text.Remove(text.Length - 1);
			}
			if (!SPUtility.StsEndsWith(contextWeb.Url, text))
			{
				return;
			}
			text2 = SPMobileUtility.GetWelcomePageUrl(contextWeb);
			if (string.IsNullOrEmpty(text2))
			{
				return;
			}
			flag = true;
		}
		else
		{
			if (SPUtility.StsStartsWith(text, '/' + SPMobileUtility.GetAppRootDirName()))
			{
				return;
			}
			if (!SPUtility.EndsWithAspNetSuffix(text))
			{
				using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.BrowseDirectories))
				{
					SPFolder folder = contextWeb.GetFolder(text);
					if (folder.Exists)
					{
						return;
					}
				}
			}
		}
		if (SPMobileUtility.SPMobileShouldBeBypassedForCurrentRequest())
		{
			return;
		}
		try
		{
			if (flag)
			{
				string serverRelativeUrlFromUrl = contextWeb.GetServerRelativeUrlFromUrl(contextWeb.Url + '/' + text2, includeQueryString: false, canonicalizeUrl: false);
				text3 = SPUtility.GetMobilePageUrl(context, contextWeb, serverRelativeUrlFromUrl);
			}
			else
			{
				text3 = SPUtility.GetMobilePageUrl(context, contextWeb, string.Empty);
			}
		}
		catch (FileNotFoundException)
		{
			SPMobileUtility.HandleException(context, SPResource.GetString("FileNotFound"));
		}
		catch (SPException ex2)
		{
			SPMobileUtility.HandleException(context, ex2.Message);
		}
		if (string.IsNullOrEmpty(text3))
		{
			string strBegining = "/" + SPUtility.ContextLayoutsFolder + "/AccessDenied.aspx";
			text3 = ((!SPUtility.StsStartsWith(text, strBegining)) ? GetMobileErrorPageUrl(text, contextWeb) : SPMobileUtility.GetAccessDeniedPageUrl(contextWeb));
		}
		string fileExtension = SPMobileUtility.GetFileExtension(text3);
		if (SPUtility.StsCompareStrings(fileExtension, "aspx") || SPUtility.StsCompareStrings(fileExtension, "ashx"))
		{
			SPMobileUtility.Redirect(text3, SPRedirectFlags.DoNotEncodeUrl, context);
		}
	}

	private static string GetMobileErrorPageUrl(string filePath, SPWeb web)
	{
		string text = string.Empty;
		string[] array = s_PathsToRewrite;
		foreach (string strBegining in array)
		{
			if (SPUtility.StsStartsWith(filePath, strBegining))
			{
				text = web.Url + filePath;
				break;
			}
		}
		if (string.IsNullOrEmpty(text))
		{
			text = web.Url + '/' + web.GetWebRelativeUrlFromUrl(filePath, includeQueryString: false, canonicalizeUrl: false);
		}
		string pageUrl = SPMobileUtility.GetPageUrl(SPMobileUtility.GetErrorPageFileNameForVersion(SPUtility.ContextCompatibilityLevel), web);
		return SPMobileUtility.AppendSourceQueryString(pageUrl, web.GetServerRelativeUrlFromUrl(text));
	}

	private static void HandleContentsRequest(System.Web.HttpContext context, SPWeb web)
	{
		PageView pageViewForContentsPage = GetPageViewForContentsPage(context);
		string contentsPageUrl = GetContentsPageUrl(context, web, includeQueryString: false, pageViewForContentsPage);
		SPUtility.Redirect(contentsPageUrl, SPRedirectFlags.Static, context);
	}

	private static void HandleUserSettingsNotInitialized(System.Web.HttpContext context, SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (web.Site == null || null == web.Site.WebApplication)
		{
			ULS.SendTraceTag(800409u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "There is no SPSite.");
			return;
		}
		SPUser user = web.CurrentUser;
		if (user == null)
		{
			ULS.SendTraceTag(800410u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "There is no current active user.");
			return;
		}
		int userId = user.ID;
		if (null == SPUserSettingsProviderManager.Local)
		{
			ULS.SendTraceTag(800411u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Unexpected, "SPUserSettingsProviderManager has not been provisioned.");
			throw new InvalidOperationException(SPResource.GetString(CultureInfo.InvariantCulture, "UserSettingsProviderManagerNotAvailable"));
		}
		SPUserSettingsProvider userSettingsProvider = web.Site.WebApplication.UserSettingsProvider;
		if (userSettingsProvider == null)
		{
			ULS.SendTraceTag(800412u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.High, "User Settings Provider '{0}' cannot be found.", web.Site.WebApplication.UserSettingsProvider);
			return;
		}
		object providerContext = userSettingsProvider.GetProviderContext(user);
		if (!userSettingsProvider.IsUserSettingsInitialized(providerContext, user))
		{
			return;
		}
		SPRegionalSettings regionalSetting = userSettingsProvider.GetUserRegionalSettings(providerContext, user);
		bool allowUnsafeUpdates = web.AllowUnsafeUpdates;
		try
		{
			SPSecurity.RunWithElevatedSiteAndWeb(web, delegate(SPSite elevatedSite, SPWeb elevatedWeb)
			{
				elevatedWeb.AllowUnsafeUpdates = true;
				SPUser userById = elevatedWeb.GetUserById(userId);
				if (regionalSetting != null && regionalSetting.IsUserRegionalSetting)
				{
					userById.RegionalSettings = regionalSetting;
				}
				else if (user.RegionalSettings != null)
				{
					userById.RegionalSettings.IsUserRegionalSetting = false;
					userById.RegionalSettings.IsDirty = true;
				}
				userById.IsUserSettingsSyncedWithProvider = true;
				userById.Update();
			});
		}
		finally
		{
			web.AllowUnsafeUpdates = allowUnsafeUpdates;
		}
	}

	private static void HandleMobileRedirect(System.Web.HttpContext context)
	{
		SPWeb contextWeb = GetContextWeb(context);
		SPMobileUtility.SetSPMobileCookieValue(context, "0", isDelete: false);
		SPMobileUtility.Redirect(contextWeb.Url, SPRedirectFlags.DoNotEncodeUrl, context);
	}

	private bool IsWebPartOnExceptionStack(Exception e)
	{
		bool result = false;
		StackTrace stackTrace = new StackTrace(e);
		for (int i = 0; i < stackTrace.FrameCount; i++)
		{
			StackFrame frame = stackTrace.GetFrame(i);
			Type declaringType = frame.GetMethod().DeclaringType;
			if (typeof(System.Web.UI.WebControls.WebParts.WebPart).IsAssignableFrom(declaringType))
			{
				result = true;
				break;
			}
		}
		return result;
	}

	private static PageView GetPageViewForContentsPage(System.Web.HttpContext context)
	{
		PageView pageView = PageView.Default;
		try
		{
			pageView = SPWeb.PageViewFromUri(context.Request.Url, context);
		}
		catch
		{
			if (pageView == PageView.Default)
			{
				pageView = PageView.Personal;
			}
		}
		return pageView;
	}

	private static string GetContentsPageUrl(System.Web.HttpContext context, SPWeb web, bool includeQueryString, PageView pageView)
	{
		return web.GetServerRelativeUrlFromUrl(SPUtility.GetLayoutsFolder(web) + "/spcontnt.aspx") + "?" + ((PageView.Default == pageView) ? "" : ((pageView == PageView.Shared) ? "PageView=Shared" : "PageView=Personal")) + "&url=" + context.Server.UrlEncode(context.Request.Url.AbsolutePath) + context.Server.UrlEncode(includeQueryString ? context.Request.Url.Query : string.Empty);
	}

	internal static void HandleAccessDenied(Exception ex)
	{
		if (ex is COMException && ((COMException)ex).ErrorCode == -2147024891)
		{
			SPUtility.HandleAccessDenied(ex);
		}
	}

	internal static void DisposeResources(System.Web.HttpContext context)
	{
		SPRequestManager.ForceDisposal();
	}

	private void FirstChanceExceptionHandler(object sender, FirstChanceExceptionEventArgs args)
	{
		Exception ex = args?.Exception;
		if (ex != null && _firstChanceExceptionSamplingCount++ % c_FirstChanceExceptionSamplingInterval == 0)
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("Exception Message:");
			stringBuilder.Append(ex.Message);
			stringBuilder.Append("\nStack Trace:");
			stringBuilder.Append(ex.StackTrace);
			string key = stringBuilder.ToString();
			if (!s_FirstChanceExceptionCount.ContainsKey(key))
			{
				s_FirstChanceExceptionCount.TryAdd(key, 0);
			}
			s_FirstChanceExceptionCount[key]++;
		}
	}

	private void UnhandledExceptionHandler(object sender, UnhandledExceptionEventArgs args)
	{
		Exception ex = ((args != null) ? (args.ExceptionObject as Exception) : null);
		if (ex == null)
		{
			return;
		}
		if (ex is InvalidCastException)
		{
			string message = ex.Message;
			string stackTrace = ex.StackTrace;
			if (stackTrace != null && message != null && stackTrace.Contains("System.Web.PartitionManager.Dispose()"))
			{
				ULS.SendTraceTag(1953194354u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Monitorable, "An InvalidCastException has occurred which may cause the w3wp.exe process to terminate abruptly and drop requests. See Microsoft Knowledge Base Article 925381. {0} {1}.", message, stackTrace);
				return;
			}
		}
		uint tagID = TaggingUtilities.ReserveTag(1630632298u);
		if (args.IsTerminating)
		{
			string text = SPResource.GetString("UnhandledExceptionOccurred", ex.Message);
			ULS.SendExceptionTag(tagID, ULSCat.msoulscat_WSS_Runtime, ex, "{0}", text);
		}
		else
		{
			ULS.SendTraceTag(tagID, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Monitorable, "(Non-Terminating UnhandledException) {0}", ex);
		}
	}

	private void UnobservedTaskExceptionHandler(object sender, UnobservedTaskExceptionEventArgs eventArgs)
	{
		eventArgs.SetObserved();
		eventArgs.Exception.Handle(delegate(Exception ex)
		{
			ULS.SendTraceTag(16819809u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Monitorable, "UnobservedTaskException: {0}", ex);
			return true;
		});
	}

	private static bool IsLoggingRequest(System.Web.HttpContext context)
	{
		if (context.Response == null)
		{
			return true;
		}
		int[] array = s_FilteredStatusCodes;
		foreach (int num in array)
		{
			if (context.Response.StatusCode == num)
			{
				return false;
			}
		}
		return true;
	}

	private static bool IsIgnoreThrottling(string uri)
	{
		bool result = false;
		if (string.IsNullOrEmpty(uri))
		{
			return result;
		}
		string[] array = s_FilesIgnoreInThrottling;
		foreach (string value in array)
		{
			if (uri.EndsWith(value, StringComparison.OrdinalIgnoreCase))
			{
				result = true;
				break;
			}
		}
		return result;
	}

	private static void SetupAdditionalHelpLink(System.Web.HttpContext httpContext, string helpMessageId, string helpKey)
	{
		IDictionary items = httpContext.Items;
		items["ErrorHelpLinkText"] = SPResource.GetString(helpMessageId);
		items["ErrorHelpKey"] = helpKey;
	}

	private static void SetupNotificationWorkItem(System.Web.HttpContext httpContext)
	{
		if (httpContext == null)
		{
			return;
		}
		httpContext.Items["Title"] = SPResource.GetString("SPOverQuotaErrorPageTitle");
		SPWeb sPWeb = null;
		try
		{
			SPContext context = SPContext.GetContext(httpContext);
			if (context != null)
			{
				sPWeb = context.Web;
			}
		}
		catch
		{
		}
		SPUtility.SetupOverQuotaWorkItem(sPWeb);
		ULS.SendTraceTag(5637527u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SpRequestModule created over quota work item for web {0}", sPWeb.ID);
	}
}
