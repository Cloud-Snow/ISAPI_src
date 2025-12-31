using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Configuration;
using System.Data;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Cryptography;
using System.Security.Permissions;
using System.Security.Principal;
using System.ServiceModel;
using System.ServiceModel.Channels;
using System.ServiceModel.Configuration;
using System.Text;
using System.Threading;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.EmailDigest;
using Microsoft.Office.Server.Search.Administration.Query;
using Microsoft.Office.Server.Search.Analytics;
using Microsoft.Office.Server.Search.ContentPush;
using Microsoft.Office.Server.Search.Discovery.Internal;
using Microsoft.Office.Server.Search.Monitoring;
using Microsoft.Office.Server.Search.Portability;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.Query.Ims.LoadBalancer;
using Microsoft.Office.Server.Search.Query.Pipeline;
using Microsoft.Office.Server.Search.Query.Pipeline.Utilities;
using Microsoft.Office.Server.Search.Query.Rules;
using Microsoft.Office.Server.Search.Query.Throttling;
using Microsoft.Office.Server.Search.RankerTuning;
using Microsoft.Office.Server.Security;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.DocumentPreview;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("E3F1B4E7-2333-4d18-A342-C9DDA8D59B9E")]
[IisWebServiceApplicationProxyBackupBehavior]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SearchServiceApplicationProxy : SPIisWebServiceApplicationProxy, ISearchServiceApplication, ISearchQueryServiceApplication, ISearchSiteAdministrationServiceApplication, IQuerypipelineManager, IDiscoveryServiceApplication, IAnalyticsServiceApplication, IQueryRuleOperations, ISearchHealthMonitoringServiceApplication, IRankingTunerServiceApplication, ISchemaOperations, ISearchAdminServiceApplication, ISearchQueryConfigurationPortabilityHandler, IQueryClientTypeOperations
{
	private delegate T WebServiceBackedOperation<T>(ISearchServiceApplication searchServiceAppChannel);

	private delegate T ImsServiceBackedOperation<T>(Microsoft.Office.Server.Search.Query.IImsService searchServiceAppChannel);

	private enum SsaOperationFlags
	{
		None,
		QueryExecute,
		ImsOperation
	}

	private const int TimeoutMaximum = 1800000;

	private const int TimeoutDefault = 120000;

	private const int TimeoutMinimum = 1000;

	internal const int WcfTimeoutDefault = 120000;

	private const int TimeoutRankTuner = 1800000;

	private const int ChannelFactoryRetriesBeforeLogging = 10;

	internal const string EnableDynamicGroupsPropertyName = "EnableDynamicGroups";

	internal const string PortalUrlPropertyName = "PortalUrl";

	internal const string Filter2RefinerPropertyName = "Filter2Refiner";

	internal const string UnifiedGroupIdsPropertyName = "UnifiedGroupIds";

	private const string ServerRedirectedUrlPropertyName = "ServerRedirectedURL";

	private const string ServerRedirectedEmbedUrlPropertyName = "ServerRedirectedEmbedURL";

	private const string ServerRedirectedPreviewUrlPropertyName = "ServerRedirectedPreviewURL";

	private const string SpWebUrlPropertyName = "SPWebUrl";

	private const string UniqueIdPropertyName = "UniqueId";

	private const string PathPropertyName = "Path";

	private const string FileTypePropertyName = "FileType";

	private const string IsExternalContentPropertyName = "IsExternalContent";

	private const string PdfFileTypeName = "pdf";

	private const string GraphEnabledSetting = "GraphEnabled";

	private const string TenantLicensesKey = "TenantLicenses";

	private const string _SearchServiceApplicationCacheKeyPrefix = "SrchSvcAppInfo_";

	private const int InitialRetryDelay = 100;

	private const int MaxRetryDelay = 60000;

	private ChannelFactory<ISearchServiceApplication> _ChannelFactory;

	private object _ChannelFactoryLock = new object();

	private string _EndpointConfigurationName;

	private int _ChannelFactoryRetries;

	private IDictionary<string, DateTime> _LastSuccessfulInvocation = new Dictionary<string, DateTime>();

	private object _LastSuccessfulInvocationLock = new object();

	private Microsoft.Office.Server.Search.Administration.ISearchObjectAccessChecker accessChecker = new Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker();

	[Persisted]
	private SPServiceLoadBalancer _LoadBalancer;

	[Persisted]
	private bool _VerboseQueryMonitoring;

	[Persisted]
	private bool mergeWithDefaultPartition;

	[Persisted]
	private int probeTimeout;

	[Persisted]
	private int probeInterval;

	[Persisted]
	private string probeQuery;

	[Persisted]
	private int dynamicGroupsLimit;

	[Persisted]
	private SPEncryptedString aesEncryptionKey;

	private Microsoft.Office.Server.Search.Query.Pipeline.Utilities.QueryParameterCache _QueryParameterCache;

	private Microsoft.Office.Server.Search.Administration.DirectoryAccess directoryAccess;

	private SearchServiceApplication._ImsQueryInternalType imsServiceDirect;

	private Microsoft.Office.Server.Search.Query.QueryPerformanceCounterManager m_queryPerformanceCounterManager;

	private static readonly TimeSpan TenantPrivacySettingEntryDuration = new TimeSpan(0, 0, 30, 0);

	private static readonly TimeSpan TenantPrivacySettingCacheDuration = new TimeSpan(7, 0, 0, 0);

	private static readonly string[] BlockedServicePlan = new string[1] { "SPO_Professional" };

	private static readonly string[] ApprovedServicePlan = new string[2] { "SPO_Enterprise", "SPO_Standard" };

	private static readonly Microsoft.Office.Server.Search.Administration.TenantPrivacySettingCache TenantPrivacySettingCache = new Microsoft.Office.Server.Search.Administration.TenantPrivacySettingCache(TenantPrivacySettingEntryDuration, TenantPrivacySettingCacheDuration);

	private SPAsyncCache<string, Microsoft.Office.Server.Search.Administration.SearchAsynchronousCacheRecord> _AsyncCache;

	private string _SearchServiceApplicationInfoCacheKey;

	private object _CacheCreatorLock;

	internal Uri DirectEndpointUri { get; set; }

	internal Uri DirectImsEndpointUri { get; set; }

	internal bool VerboseQueryMonitoring
	{
		get
		{
			return _VerboseQueryMonitoring;
		}
		set
		{
			_VerboseQueryMonitoring = value;
		}
	}

	internal Microsoft.Office.Server.Search.Query.Pipeline.Utilities.QueryParameterCache QueryParameterCache
	{
		get
		{
			if (_QueryParameterCache == null)
			{
				_QueryParameterCache = new Microsoft.Office.Server.Search.Query.Pipeline.Utilities.QueryParameterCache(this);
			}
			return _QueryParameterCache;
		}
	}

	public bool MergeWithDefaultPartition
	{
		get
		{
			return mergeWithDefaultPartition;
		}
		set
		{
			mergeWithDefaultPartition = value;
		}
	}

	public int ProbeTimeout
	{
		get
		{
			if (probeTimeout == 0)
			{
				probeTimeout = 500;
			}
			return probeTimeout;
		}
		set
		{
			probeTimeout = value;
		}
	}

	public int ProbeInterval
	{
		get
		{
			if (probeInterval == 0)
			{
				probeInterval = 15000;
			}
			return probeInterval;
		}
		set
		{
			probeInterval = value;
		}
	}

	public string ProbeQuery
	{
		get
		{
			return probeQuery;
		}
		set
		{
			probeQuery = value;
		}
	}

	public int DynamicGroupsLimit
	{
		get
		{
			if (dynamicGroupsLimit == 0)
			{
				dynamicGroupsLimit = 1000;
			}
			return dynamicGroupsLimit;
		}
		set
		{
			if (value < 0)
			{
				throw new ArgumentException("DynamicGroupsLimit cannot be a negative value");
			}
			dynamicGroupsLimit = value;
		}
	}

	public LocationConfigurationCollection LocationConfigurations => Microsoft.Office.Server.Search.Administration.LocationCacheManager.GetLocationCache(this, forceRefresh: false).LocationConfigurations;

	private Microsoft.Office.Server.Search.Administration.DirectoryAccess DirectoryAccess
	{
		get
		{
			if (directoryAccess == null)
			{
				directoryAccess = new Microsoft.Office.Server.Search.Administration.DirectoryAccessLocal(DynamicGroupsLimit);
				directoryAccess.Open(null);
			}
			return directoryAccess;
		}
	}

	private static bool DoWeHaveSpContextWeb
	{
		get
		{
			if (SPContext.Current != null)
			{
				return SPContext.Current.Web != null;
			}
			return false;
		}
	}

	internal Microsoft.Office.Server.Search.Query.QueryPerformanceCounterManager QueryPerformanceCounterManager
	{
		get
		{
			if (m_queryPerformanceCounterManager == null)
			{
				m_queryPerformanceCounterManager = new Microsoft.Office.Server.Search.Query.QueryPerformanceCounterManager(base.Name);
			}
			return m_queryPerformanceCounterManager;
		}
	}

	private object CacheCreatorLock
	{
		get
		{
			if (_CacheCreatorLock == null)
			{
				object value = new object();
				Interlocked.CompareExchange(ref _CacheCreatorLock, value, null);
			}
			return _CacheCreatorLock;
		}
	}

	internal byte[] AESEncryptionKey
	{
		get
		{
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				SecureString secureStringValue = aesEncryptionKey.SecureStringValue;
				string text = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SecureStringToString(secureStringValue);
				return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.StringToBytes(text);
			}
		}
	}

	public override string TypeName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_SearchServiceApplicationProxy_Type_Text);

	public FASTAdminProxy FASTAdminProxy
	{
		get
		{
			if (!IsFASTAdminEnabled)
			{
				return null;
			}
			return FASTAdminProxy.GetInstance(this);
		}
	}

	internal bool IsFASTAdminEnabled => !string.IsNullOrEmpty((string)FASTUserContextManagement.GetCachedSearchServiceAppProperty(FastServiceApplicationProperties.FASTSearchAdminServiceLocation));

	internal Microsoft.Office.Server.Search.Administration.UserContextManagement FASTUserContextManagement => Microsoft.Office.Server.Search.Administration.UserContextManagement.GetInstance(this);

	private static bool GetCachedGraphSetting(SPSiteSubscription sPSiteSubscription, out bool dbSettingExists, out bool tenantIsLicensed, VariantConfigurationSnapshot snapshot)
	{
		if (TenantPrivacySettingCache.TryGetSetting(sPSiteSubscription.Id, out var cachedValue, out dbSettingExists, out tenantIsLicensed))
		{
			return cachedValue;
		}
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(sPSiteSubscription);
		if (LicenseGuardIsFlighted(snapshot))
		{
			if (settings.TryGetAdminProperty("TenantLicenses", out string value))
			{
				tenantIsLicensed = CheckLicenses(value, sPSiteSubscription);
			}
			else
			{
				tenantIsLicensed = true;
			}
		}
		else
		{
			tenantIsLicensed = true;
		}
		if (settings.TryGetProperty("GraphEnabled", out cachedValue))
		{
			TenantPrivacySettingCache.SetSetting(sPSiteSubscription.Id, cachedValue, dbState: true, tenantIsLicensed);
			dbSettingExists = true;
			return cachedValue;
		}
		TenantPrivacySettingCache.SetSetting(sPSiteSubscription.Id, value: true, dbState: false, tenantIsLicensed);
		dbSettingExists = false;
		return true;
	}

	private static bool CheckLicenses(string licenses, SPSiteSubscription sPSiteSubscription)
	{
		List<string> source = (from l in licenses.Split(',')
			select l.Trim()).ToList();
		bool flag = source.Any((string license) => BlockedServicePlan.Contains(license));
		if (flag)
		{
			flag = !source.Any((string license) => ApprovedServicePlan.Contains(license));
		}
		if (flag)
		{
			ULS.SendTraceTag(7435997u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, string.Format("SearchServiceApplicationProxy::CheckLicenses - Tenant is NOT licensed for Graph queries. TenantId: {1} Licenses listed: {0}", licenses, sPSiteSubscription.Id));
			return false;
		}
		ULS.SendTraceTag(7435998u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, string.Format("SearchServiceApplicationProxy::CheckLicenses - Tenant is licensed for Graph queries. TenantId: {1} Licenses listed: {0}", licenses, sPSiteSubscription.Id));
		return true;
	}

	private void EnsureCacheInitialized()
	{
		if (_AsyncCache != null)
		{
			return;
		}
		lock (CacheCreatorLock)
		{
			if (_AsyncCache == null)
			{
				_AsyncCache = new SPAsyncCache<string, Microsoft.Office.Server.Search.Administration.SearchAsynchronousCacheRecord>("Search Proxy Cache", RefreshAsyncCache);
				_AsyncCache.CacheDuration = new TimeSpan(0, 10, 0);
				_SearchServiceApplicationInfoCacheKey = "SrchSvcAppInfo_" + base.Id.ToString();
				_AsyncCache.GetValue(_SearchServiceApplicationInfoCacheKey, asynchronous: false);
			}
		}
	}

	private Microsoft.Office.Server.Search.Administration.SearchAsynchronousCacheRecord RefreshAsyncCache(string key)
	{
		if (_SearchServiceApplicationInfoCacheKey.Equals(key, StringComparison.Ordinal))
		{
			SearchServiceApplicationInfo searchServiceApplicationInfo = GetSearchServiceApplicationInfo();
			Microsoft.Office.Server.Search.Administration.SearchAsynchronousCacheRecord searchAsynchronousCacheRecord = new Microsoft.Office.Server.Search.Administration.SearchAsynchronousCacheRecord();
			searchAsynchronousCacheRecord.Value = searchServiceApplicationInfo;
			return searchAsynchronousCacheRecord;
		}
		return null;
	}

	internal SearchServiceApplicationInfo GetCachedSearchServiceApplicationInfo()
	{
		EnsureCacheInitialized();
		Microsoft.Office.Server.Search.Administration.SearchAsynchronousCacheRecord searchAsynchronousCacheRecord = _AsyncCache[_SearchServiceApplicationInfoCacheKey];
		if (searchAsynchronousCacheRecord == null)
		{
			return null;
		}
		return searchAsynchronousCacheRecord.Value as SearchServiceApplicationInfo;
	}

	public SearchServiceApplicationProxy()
	{
	}

	public SearchServiceApplicationProxy(string name, SearchQueryAndSiteSettingsServiceProxy serviceProxy, Uri serviceApplicationAddress)
		: this(name, serviceProxy, serviceApplicationAddress, SPPartitionOptions.UnPartitioned)
	{
	}

	internal SearchServiceApplicationProxy(string name, SearchQueryAndSiteSettingsServiceProxy serviceProxy, Uri serviceApplicationAddress, SPPartitionOptions partitionOptions)
		: base(name, serviceProxy, serviceApplicationAddress)
	{
		_LoadBalancer = new SPRoundRobinServiceLoadBalancer(serviceApplicationAddress);
		base.Status = SPObjectStatus.Disabled;
		SPServiceApplicationProxyUtilities.SetPartitionOptions(this, partitionOptions);
	}

	private SearchServiceApplication._ImsQueryInternalType CreateImsQueryInternal()
	{
		SearchServiceApplication._ImsQueryInternalType imsQueryInternalType = imsServiceDirect;
		if (imsQueryInternalType == null)
		{
			SearchServiceApplicationInfo searchServiceApplicationInfo = GetSearchServiceApplicationInfo();
			imsQueryInternalType = (imsServiceDirect = new SearchServiceApplication._ImsQueryInternalType(this, new Microsoft.Office.Server.Search.Query.Ims.LoadBalancer.ImsClientSettings
			{
				Id = searchServiceApplicationInfo.SearchServiceApplicationId,
				ApplicationName = base.Name,
				DefaultQueryTimeout = 120000,
				ProbeInterval = ProbeInterval,
				ProbeTimeout = ProbeTimeout,
				UseStaticLoadBalancer = false,
				QueryPerformanceCounterManager = QueryPerformanceCounterManager,
				CreateChannelFactory = CreateChannelFactory<Microsoft.Office.Server.Search.Query.IImsService>
			}));
		}
		return imsQueryInternalType;
	}

	public override void Provision()
	{
		_LoadBalancer.Provision();
		ULS.SendTraceTag(1684748409u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Provisioning TraceDiagnosticsProvider.");
		TraceDiagnosticsProvider.ProvisionJob(SearchService.Service);
		GenerateAESEncryptionKey();
		base.Provision();
		base.Status = SPObjectStatus.Online;
		Update();
		AnalyticsAdministration.InstallUsageDefinitions();
	}

	public override void Unprovision(bool deleteData)
	{
		_LoadBalancer.Unprovision();
		base.Unprovision(deleteData);
		base.Status = SPObjectStatus.Disabled;
		Update();
	}

	private ISearchServiceApplication GetChannel(Uri address, bool asService)
	{
		EndpointAddress address2 = new EndpointAddress(address);
		string endpointConfigurationName = GetEndpointConfigurationName(address);
		if (_ChannelFactory == null || endpointConfigurationName != _EndpointConfigurationName)
		{
			lock (_ChannelFactoryLock)
			{
				_ChannelFactoryRetries++;
				if (_ChannelFactoryRetries > 10)
				{
					ULS.SendTraceTag(3220357u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::GetChannel-- {0} consecutive unsuccessful attempts to (re)create channel factory", _ChannelFactoryRetries);
					_ChannelFactoryRetries = 0;
				}
				if (_ChannelFactory == null || endpointConfigurationName != _EndpointConfigurationName)
				{
					_ChannelFactory = CreateChannelFactory<ISearchServiceApplication>(endpointConfigurationName);
					_EndpointConfigurationName = endpointConfigurationName;
				}
			}
		}
		DateTime utcNow = DateTime.UtcNow;
		ISearchServiceApplication result;
		try
		{
			result = ((!asService) ? _ChannelFactory.CreateChannelActingAsLoggedOnUser(address2) : _ChannelFactory.CreateChannelAsProcess(address2));
			_ChannelFactoryRetries = 0;
		}
		catch (Exception)
		{
			lock (_ChannelFactoryLock)
			{
				_ChannelFactory = null;
			}
			throw;
		}
		DateTime utcNow2 = DateTime.UtcNow;
		double totalMilliseconds = (utcNow2 - utcNow).TotalMilliseconds;
		ULS.SendTraceTag(1684748410u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::GetChannel--Channel Creation time: {0}", totalMilliseconds.ToString());
		return result;
	}

	private bool IsProbeExpired(string endpoint)
	{
		DateTime value;
		lock (_LastSuccessfulInvocationLock)
		{
			if (!_LastSuccessfulInvocation.TryGetValue(endpoint, out value))
			{
				return true;
			}
		}
		return (DateTime.UtcNow - value).TotalMilliseconds > (double)ProbeInterval;
	}

	private void RecordSuccessfulInvocation(string endpoint)
	{
		DateTime utcNow = DateTime.UtcNow;
		lock (_LastSuccessfulInvocationLock)
		{
			_LastSuccessfulInvocation[endpoint] = utcNow;
		}
	}

	private void ProbeBeforeNextInvocation(string endpoint)
	{
		lock (_LastSuccessfulInvocationLock)
		{
			_LastSuccessfulInvocation.Remove(endpoint);
		}
	}

	private bool IsTimeoutAcceptable(TimeSpan timeout)
	{
		if (timeout.TotalMilliseconds >= Convert.ToDouble(1000))
		{
			return true;
		}
		return false;
	}

	private TimeSpan GetDefaultTimeout()
	{
		return new TimeSpan(0, 0, 0, 0, 120000);
	}

	private TimeSpan GetAcceptableTimeout(TimeSpan timeout)
	{
		if (IsTimeoutAcceptable(timeout))
		{
			return timeout;
		}
		if (timeout.TotalMilliseconds == Convert.ToDouble(0))
		{
			return new TimeSpan(0, 0, 0, 0, 1800000);
		}
		return GetDefaultTimeout();
	}

	private string GetEndpointConfigurationName(Uri address)
	{
		if (null == address)
		{
			throw new ArgumentNullException("address");
		}
		if (address.Scheme == Uri.UriSchemeNetTcp)
		{
			return string.Empty;
		}
		if (address.Scheme == Uri.UriSchemeHttps)
		{
			return "https";
		}
		return "http";
	}

	internal Configuration OpenClientConfigurationInternal(string path)
	{
		return OpenClientConfiguration(path);
	}

	private ChannelFactory<T> CreateChannelFactory<T>(string endpointConfigurationName)
	{
		DateTime utcNow = DateTime.UtcNow;
		string currentGenericSetupPath = SPUtility.GetCurrentGenericSetupPath("WebClients\\SearchService");
		Configuration configuration = OpenClientConfiguration(currentGenericSetupPath);
		ConfigurationChannelFactory<T> configurationChannelFactory = new ConfigurationChannelFactory<T>(endpointConfigurationName, configuration, null);
		configurationChannelFactory.ConfigureCredentials(SPServiceAuthenticationMode.Claims);
		DateTime utcNow2 = DateTime.UtcNow;
		double totalMilliseconds = (utcNow2 - utcNow).TotalMilliseconds;
		ULS.SendTraceTag(1684748592u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::CreateChannelFactory--Factory creation Time: {0}", totalMilliseconds.ToString());
		return configurationChannelFactory;
	}

	private List<Guid> GetUnifiedGroups(IIdentity identity)
	{
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		Guid userId = DirectoryAccess.GetDirectoryUserId(identity);
		List<Guid> list = new List<Guid>(DirectoryAccess.LookupMembership(identity.Name, ref userId));
		ULS.SendTraceTag(5595728u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy: Get groups for user <name>{0}</name> (directory ID <name>{1}</name>) : {2} groups in {3} ms", identity.Name ?? "(null)", userId, list.Count, stopwatch.ElapsedMilliseconds);
		stopwatch.Stop();
		return list;
	}

	private void UpdateQueryProperties(QueryProperties properties, VariantConfigurationSnapshot snapshot)
	{
		UpdateQueryProperties(SsaOperationFlags.None, properties, snapshot, null);
	}

	private void UpdateQueryProperties(SsaOperationFlags operationFlags, QueryProperties properties, VariantConfigurationSnapshot snapshot)
	{
		UpdateQueryProperties(operationFlags, properties, snapshot, null);
	}

	private void UpdateQueryProperties(SsaOperationFlags operationFlags, QueryProperties properties, VariantConfigurationSnapshot snapshot, SPContext context)
	{
		bool flag = false;
		bool flag2 = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo();
		if (flag2 && properties.TryGetValue("EnableDynamicGroups", out var value))
		{
			if (value is bool)
			{
				flag = (bool)value;
			}
			else if (value is string)
			{
				flag = "true".Equals((string)value, StringComparison.OrdinalIgnoreCase);
			}
		}
		bool flag3;
		bool flag4;
		bool flag5;
		if (context != null)
		{
			flag3 = flag2 && VariantConfiguration.IsExpFeatureToggleEnabled(context, ExpFeatureId.UnifiedGroups2) && VariantConfiguration.IsExpFeatureToggleEnabled(context, ExpFeatureId.DynamicClaims) && VariantConfiguration.IsExpFeatureToggleEnabled(context, ExpFeatureId.JustInTimeAugmentation) && (flag || VariantConfiguration.IsExpFeatureToggleEnabled(context, ExpFeatureId.SearchWithUnifiedGroups));
			flag4 = flag2 && VariantConfiguration.IsExpFeatureToggleEnabled(context, ExpFeatureId.DynamicClaims) && !VariantConfiguration.IsExpFeatureToggleEnabled(context, ExpFeatureId.SearchWithUnifiedGroups) && VariantConfiguration.IsExpFeatureToggleEnabled(context, ExpFeatureId.JustInTimeAugmentation);
			flag5 = VariantConfiguration.IsExpFeatureToggleEnabled(context, ExpFeatureId.Filter2Refiner);
		}
		else
		{
			flag3 = flag2 && snapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.UnifiedGroups2, new KeyValuePair<string, string>[0]).Enabled && snapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.DynamicClaims, new KeyValuePair<string, string>[0]).Enabled && snapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.JustInTimeAugmentation, new KeyValuePair<string, string>[0]).Enabled && (flag || snapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.SearchWithUnifiedGroups, new KeyValuePair<string, string>[0]).Enabled);
			flag4 = flag2 && snapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.DynamicClaims, new KeyValuePair<string, string>[0]).Enabled && !snapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.SearchWithUnifiedGroups, new KeyValuePair<string, string>[0]).Enabled && snapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.JustInTimeAugmentation, new KeyValuePair<string, string>[0]).Enabled;
			flag5 = snapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.Filter2Refiner, new KeyValuePair<string, string>[0]).Enabled;
		}
		properties["EnableDynamicGroups"] = flag3;
		properties["Filter2Refiner"] = flag5;
		properties.CorrelationId = ULS.CorrelationGet();
		properties["UnifiedGroupIds"] = null;
		properties["PortalUrl"] = null;
		bool flag6 = false;
		try
		{
			if ((operationFlags & SsaOperationFlags.QueryExecute) != SsaOperationFlags.None && Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo())
			{
				SPAppRequestContext current = SPAppRequestContext.Current;
				if (current != null && current.IsAppOnlyRequest)
				{
					bool flag7 = false;
					SPServiceContext current2 = SPServiceContext.Current;
					if (current2 != null)
					{
						flag7 = current.HasFullControl(current2);
					}
					if (flag7)
					{
						ULS.SendTraceTag(6341400u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "SearchServiceApplicationProxy: Application has full control, SearchAllTenantContent = {0}", properties["SearchAllTenantContent"] ?? "(default to false)");
						flag6 = true;
					}
					else if (SPContext.Current != null && SPServiceContext.Current != null)
					{
						SPAppPrincipalPermissionsManager sPAppPrincipalPermissionsManager = new SPAppPrincipalPermissionsManager(SPContext.Current.Web);
						SPAppPrincipal appPrincipal = current.GetAppPrincipal(SPServiceContext.Current);
						SPAppPrincipalPermissionKind appPrincipalSiteSubscriptionContentPermission = sPAppPrincipalPermissionsManager.GetAppPrincipalSiteSubscriptionContentPermission(appPrincipal);
						flag6 = appPrincipalSiteSubscriptionContentPermission == SPAppPrincipalPermissionKind.Read || appPrincipalSiteSubscriptionContentPermission == SPAppPrincipalPermissionKind.Write || appPrincipalSiteSubscriptionContentPermission == SPAppPrincipalPermissionKind.Manage || appPrincipalSiteSubscriptionContentPermission == SPAppPrincipalPermissionKind.FullControl;
						if (flag6)
						{
							ULS.SendTraceTag(6341401u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "SearchServiceApplicationProxy: AppPrincipal {0} has tenant scope permission {1}, enabling SearchAllTenantContent", appPrincipal.NameIdentifier, appPrincipalSiteSubscriptionContentPermission);
							properties["SearchAllTenantContent"] = true;
						}
						else
						{
							ULS.SendTraceTag(7476572u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "SearchServiceApplicationProxy: AppPrincipal {0} does not have permissions for app-only search, not enabling SearchAllTenantContent", appPrincipal.NameIdentifier);
						}
					}
					else
					{
						ULS.SendTraceTag(6579799u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "SearchServiceApplicationProxy: SPContext or SPServiceContext null, skipping SearchAllTenantContent.");
					}
				}
			}
		}
		finally
		{
			if (!flag6 && properties.ContainsKey("SearchAllTenantContent"))
			{
				ULS.SendTraceTag(6341402u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy: SearchAllTenantContent was requested but not authorized, forcing property to false");
				properties["SearchAllTenantContent"] = false;
			}
		}
		if ((operationFlags & SsaOperationFlags.QueryExecute) != SsaOperationFlags.None)
		{
			if (flag3)
			{
				properties["UnifiedGroupIds"] = GetUnifiedGroups(Thread.CurrentPrincipal.Identity);
			}
			else if (flag4)
			{
				properties["UnifiedGroupIds"] = new List<Guid> { Guid.Empty };
			}
			Microsoft.Office.Server.Search.Administration.UrlMapper.Instance().GetUrlMapping(properties);
		}
	}

	private void GenerateAESEncryptionKey()
	{
		if (aesEncryptionKey != null)
		{
			return;
		}
		try
		{
			using AesCryptoServiceProvider aesCryptoServiceProvider = new AesCryptoServiceProvider();
			aesCryptoServiceProvider.KeySize = 128;
			aesCryptoServiceProvider.GenerateKey();
			aesEncryptionKey = new SPEncryptedString(null, this);
			aesEncryptionKey.UpdateSecureStringValue(SPSecureString.FromString(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.BytesToString(aesCryptoServiceProvider.Key)));
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1339914u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Failed to generate random encryption key. Exception: {0}", ex);
			throw;
		}
	}

	private void ThrowGenericQueryException(string operationName)
	{
		if (!string.Equals(operationName, "Execute"))
		{
			return;
		}
		throw new InternalQueryErrorException();
	}

	private static void ValidateUserInProcessGroup()
	{
		NTAccount nTAccount = new NTAccount("WSS_ADMIN_WPG");
		if (nTAccount == null)
		{
			ULS.SendTraceTag(2392464u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Tried to create NTAccount for the administrative process group {0} but got a null NTAccount.", "WSS_ADMIN_WPG");
			throw new InvalidOperationException();
		}
		IdentityReference identityReference = nTAccount.Translate(typeof(SecurityIdentifier));
		if (identityReference == null)
		{
			ULS.SendTraceTag(2392466u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Tried to translate NTAccount for the administrative process group {0} to a SecurityIdentifier but got a null SecurityIdentifier.", "WSS_ADMIN_WPG");
			throw new InvalidOperationException();
		}
		WindowsIdentity current = WindowsIdentity.GetCurrent();
		if (!current.Groups.Contains(identityReference))
		{
			ULS.SendTraceTag(2392468u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "GetCrawledUrls: Current user {0} does not have permission to access crawl log data for all tenants.", current.Name);
			throw new UnauthorizedAccessException();
		}
	}

	private static bool IsGraphQueryFlightedForTenant(VariantConfigurationSnapshot snapshot)
	{
		SPContext current = SPContext.Current;
		if (current != null)
		{
			return VariantConfiguration.IsExpFeatureToggleEnabled(current, ExpFeatureId.GraphQueryEnabled);
		}
		return snapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.GraphQueryEnabled, new KeyValuePair<string, string>[0])?.Enabled ?? false;
	}

	private static bool IsCachePreWarmingFlighted(VariantConfigurationSnapshot snapshot)
	{
		SPContext current = SPContext.Current;
		if (current != null)
		{
			return VariantConfiguration.IsExpFeatureToggleEnabled(current, ExpFeatureId.CacheWarmupEnabled);
		}
		return snapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.CacheWarmupEnabled, new KeyValuePair<string, string>[0])?.Enabled ?? false;
	}

	public string GetSearchTerms(KeywordQueryProperties properties)
	{
		VariantConfigurationSnapshot newSnapshot = VariantConfiguration.GetNewSnapshot();
		UpdateQueryProperties(SsaOperationFlags.ImsOperation, properties, newSnapshot);
		SearchServiceApplication._ImsQueryInternalType imsQueryInternalType = CreateImsQueryInternal();
		if (imsQueryInternalType != null)
		{
			if (properties.RemainingDeserializationSkips == 2)
			{
				properties.RemainingDeserializationSkips = 1;
			}
			try
			{
				return imsQueryInternalType.GetSearchTerms(properties);
			}
			catch (SPException innerEx)
			{
				throw new InternalQueryErrorException(innerEx);
			}
		}
		return DoImsServiceBackedOperation("GetSearchTerms", (ISearchServiceApplication serviceApplication) => serviceApplication.GetSearchTerms(properties));
	}

	public List<Uri> GetImsEndpointAddresses()
	{
		return DoWebServiceBackedOperation("GetImsEndpointAddresses", asService: true, (ISearchServiceApplication serviceApplication) => serviceApplication.GetImsEndpointAddresses());
	}

	private void LogQueryExecuteSuccess(bool graphQuery, bool graphSource, bool cacheWarmup, string id, ResultTableCollection results, QueryProperties properties)
	{
		if (graphQuery || graphSource)
		{
			ULS.SendTraceTag(3678360u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::Execute--Id:{0} Elapsed Time: {1} IMSProxyTime {2} QP Time: {3} Client Type {4} TenantId {5}", id, results.ElapsedTime, results.IMSProxyTime, results.QueryProcessingTime, properties.ClientType, properties.PartitionId);
		}
		else if (cacheWarmup)
		{
			ULS.SendTraceTag(4862920u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::Execute Cache Warmup--Id:{0} Elapsed Time: {1} IMSProxyTime {2} QP Time: {3} Client Type {4} TenantId {5}", id, results.ElapsedTime, results.IMSProxyTime, results.QueryProcessingTime, properties.ClientType, properties.PartitionId);
		}
		else
		{
			ULS.SendTraceTag(1684748593u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::Execute--Id:{0} Elapsed Time: {1} IMSProxyTime {2} QP Time: {3} Client Type {4} TenantId {5}", id, results.ElapsedTime, results.IMSProxyTime, results.QueryProcessingTime, properties.ClientType, properties.PartitionId);
		}
	}

	private void LogQueryExecuteFailure(bool graphQuery, bool graphSource, bool cacheWarmup, string id, Exception e, long elapsedMilliseconds, QueryProperties properties)
	{
		if (graphQuery || graphSource)
		{
			ULS.SendTraceTag(3678361u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::Execute exception--Id:{0} Elapsed Time: {1} Client Type {2} TenantId {3} Exception {4}", id, elapsedMilliseconds, properties.ClientType, properties.PartitionId, e);
		}
		else if (cacheWarmup)
		{
			ULS.SendTraceTag(4862921u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::Execute Cache Warmup exception--Id:{0} Elapsed Time: {1} Client Type {2} TenantId {3} Exception {4}", id, elapsedMilliseconds, properties.ClientType, properties.PartitionId, e);
		}
		else
		{
			ULS.SendTraceTag(3024583u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::Execute exception--Id:{0} Elapsed Time: {1} Client Type {2} TenantId {3} Exception {4}", id, elapsedMilliseconds, properties.ClientType, properties.PartitionId, e);
		}
	}

	public ResultTableCollection Execute(QueryProperties properties)
	{
		VariantConfigurationSnapshot snapshot = VariantConfiguration.GetNewSnapshot();
		bool cacheWarmup = properties.ContainsKey("CacheWarmup");
		if (cacheWarmup)
		{
			if (IsCachePreWarmingFlighted(snapshot))
			{
				if (!(properties["CacheWarmup"] is string s))
				{
					throw new InvalidPropertyException("CacheWarmup", "Value is null");
				}
				if (!int.TryParse(s, out var result))
				{
					throw new InvalidPropertyException("CacheWarmup", "Value is of incorrect type. Must be of type Int32.");
				}
				ULS.SendTraceTag(4862922u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "SearchServiceApplicationProxy::Execute--Cache Warmup: {0}", result);
			}
			else
			{
				properties["CacheWarmup"] = "0";
			}
		}
		bool graphQuery = properties.ContainsKey("GraphQuery");
		bool graphSource = properties.SourceId == Source.GraphSourceId;
		CheckIsRankDetailQuery(properties);
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo() && (graphQuery || graphSource))
		{
			if (GraphQueryDisabledForEveryone(snapshot))
			{
				ULS.SendTraceTag(6579154u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::Execute--Graph queries disabled for everyone.");
				ThrowGraphQueryException();
			}
			SPSiteSubscription sPSiteSubscription = null;
			string text = string.Empty;
			if (SPContext.Current != null)
			{
				sPSiteSubscription = SPContext.Current.SiteSubscription;
				if (SPContext.Current.Web != null && SPContext.Current.Web.CurrentUser != null)
				{
					text = SPContext.Current.Web.CurrentUser.LoginName;
				}
			}
			else if (!Guid.Empty.Equals(properties.PartitionId))
			{
				sPSiteSubscription = SPSiteSubscription.Create(properties.PartitionId);
			}
			if (sPSiteSubscription != null)
			{
				ULS.SendTraceTag(7082959u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "SearchServiceApplicationProxy::Execute--Evaluating Graph query status for TenantId : {0}, User : <name>{1}</name>.", sPSiteSubscription.Id, text);
				bool dbSettingExists;
				bool tenantIsLicensed;
				bool cachedGraphSetting = GetCachedGraphSetting(sPSiteSubscription, out dbSettingExists, out tenantIsLicensed, snapshot);
				bool flag = true;
				if (!cachedGraphSetting && dbSettingExists)
				{
					ULS.SendTraceTag(4540234u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::Execute--Graph queries disabled for tenant. TenantId {0}", sPSiteSubscription.Id);
					flag = false;
				}
				else if (!IsGraphQueryFlightedForTenant(snapshot) && !dbSettingExists)
				{
					ULS.SendTraceTag(4588250u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "SearchServiceApplicationProxy::Execute--Unable to execute graph query due to flight disabled.");
					flag = false;
				}
				else if (!tenantIsLicensed)
				{
					ULS.SendTraceTag(7435999u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "SearchServiceApplicationProxy::Execute--Unable to execute graph query due to license restrictions.");
					flag = false;
				}
				if (!flag)
				{
					if (Microsoft.Office.Server.Search.Administration.XamHeartbeatUserHelper.IsXamHeartbeatUser(text))
					{
						ULS.SendTraceTag(7082960u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "SearchServiceApplicationProxy::Execute--User is identified as XamHb. Allow graph query.");
					}
					else
					{
						ThrowGraphQueryException();
					}
				}
			}
			if (!graphSource)
			{
				SetSourceIdForGraphQuery(properties);
			}
		}
		SPContext context = SPContext.Current;
		UpdateQueryProperties((SsaOperationFlags)3, properties, snapshot, context);
		List<string> propertiesToRemove = new List<string>();
		if (IsQueryTimeServerRedirectedUrlsEnabled(context, snapshot))
		{
			propertiesToRemove = EnsurePreviewProperties(properties);
		}
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		SearchServiceApplication._ImsQueryInternalType imsQueryInternalType = CreateImsQueryInternal();
		if (imsQueryInternalType != null)
		{
			if (properties.RemainingDeserializationSkips == 2)
			{
				properties.RemainingDeserializationSkips = 1;
			}
			try
			{
				ResultTableCollection resultTableCollection = imsQueryInternalType.Execute(properties, Guid.Empty);
				resultTableCollection.EnsureDeserialized();
				stopwatch.Stop();
				resultTableCollection.ElapsedTime = (int)stopwatch.ElapsedMilliseconds;
				if (IsQueryTimeServerRedirectedUrlsEnabled(context, snapshot))
				{
					string name = $"GenerateServerRedirectedProperties SPContextWeb: '{DoWeHaveSpContextWeb}'";
					using (new SPMonitoredScope(name, TraceSeverity.Medium))
					{
						GenerateServerRedirectedProperties(resultTableCollection, propertiesToRemove);
					}
				}
				LogQueryExecuteSuccess(graphQuery, graphSource, cacheWarmup, "IMSDirect", resultTableCollection, properties);
				return resultTableCollection;
			}
			catch (SPException ex)
			{
				stopwatch.Stop();
				LogQueryExecuteFailure(graphQuery, graphSource, cacheWarmup, "IMSDirect", ex, stopwatch.ElapsedMilliseconds, properties);
				throw new InternalQueryErrorException(ex);
			}
			catch (Exception e)
			{
				stopwatch.Stop();
				LogQueryExecuteFailure(graphQuery, graphSource, cacheWarmup, "IMSDirect", e, stopwatch.ElapsedMilliseconds, properties);
				throw;
			}
		}
		stopwatch.Stop();
		return DoImsServiceBackedOperation("Execute", properties.Timeout, properties.WcfTimeout, delegate(ISearchServiceApplication serviceApplication)
		{
			Stopwatch stopwatch2 = new Stopwatch();
			stopwatch2.Start();
			try
			{
				ResultTableCollection resultTableCollection2 = serviceApplication.Execute(properties);
				stopwatch2.Stop();
				resultTableCollection2.ElapsedTime = (int)stopwatch2.ElapsedMilliseconds;
				if (IsQueryTimeServerRedirectedUrlsEnabled(context, snapshot))
				{
					string name2 = $"GenerateServerRedirectedProperties SPContextWeb: '{DoWeHaveSpContextWeb}'";
					using (new SPMonitoredScope(name2, TraceSeverity.Medium))
					{
						GenerateServerRedirectedProperties(resultTableCollection2, propertiesToRemove);
					}
				}
				LogQueryExecuteSuccess(graphQuery, graphSource, cacheWarmup, string.Empty, resultTableCollection2, properties);
				return resultTableCollection2;
			}
			catch (Exception ex2)
			{
				stopwatch2.Stop();
				LogQueryExecuteFailure(graphQuery, graphSource, cacheWarmup, string.Empty, ex2, stopwatch2.ElapsedMilliseconds, properties);
				throw ex2;
			}
		});
	}

	private static bool LicenseGuardIsFlighted(VariantConfigurationSnapshot snapshot)
	{
		SPContext current = SPContext.Current;
		if (current != null)
		{
			return VariantConfiguration.IsExpFeatureToggleEnabled(current, ExpFeatureId.GraphQueryLicenseGuard);
		}
		return snapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.GraphQueryLicenseGuard, new KeyValuePair<string, string>[0])?.Enabled ?? false;
	}

	private static void SetSourceIdForGraphQuery(QueryProperties properties)
	{
		Guid sourceId = properties.SourceId;
		properties.SourceId = Source.GraphSourceId;
		ULS.SendTraceTag(4588249u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, string.Concat("SearchServiceApplicationProxy::Execute--Rewriting source id from ", sourceId, " to ", properties.SourceId));
	}

	private bool GraphQueryDisabledForEveryone(VariantConfigurationSnapshot snapshot)
	{
		SPContext current = SPContext.Current;
		if (current != null)
		{
			return VariantConfiguration.IsExpFeatureToggleEnabled(current, ExpFeatureId.GraphQuery_Disabled);
		}
		return snapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.GraphQuery_Disabled, new KeyValuePair<string, string>[0])?.Enabled ?? false;
	}

	private static void ThrowGraphQueryException()
	{
		throw new QueryMalformedException("Graph queries currently disabled.");
	}

	private static bool IsQueryTimeServerRedirectedUrlsEnabled(SPContext context, VariantConfigurationSnapshot snapshot)
	{
		if (context != null)
		{
			return VariantConfiguration.IsExpFeatureToggleEnabled(context, ExpFeatureId.QueryTimeServerRedirectedUrls);
		}
		return snapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.QueryTimeServerRedirectedUrls, new KeyValuePair<string, string>[0])?.Enabled ?? false;
	}

	internal static void GenerateServerRedirectedProperties(ResultTableCollection results, List<string> propertiesToRemove)
	{
		if (!results.Exists(KnownTableTypes.RelevantResults))
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(6111965u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "QueryTimeServerRedirectedProperties::ResultTable contains no RelevantResults tables, nothing to do.");
			}
			return;
		}
		IEnumerable<ResultTable> enumerable = results.Filter("TableType", KnownTableTypes.RelevantResults);
		foreach (ResultTable item in enumerable)
		{
			GenerateServerRedirectedProperties(item);
			RemovePropertiesFromResultTable(propertiesToRemove, item);
		}
	}

	internal static void RemovePropertiesFromResultTable(List<string> propertiesToRemove, ResultTable resultTable)
	{
		if (resultTable == null || propertiesToRemove == null)
		{
			return;
		}
		foreach (string item in propertiesToRemove.Where(resultTable.ContainsColumn))
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(6111966u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "QueryTimeServerRedirectedProperties::Removing column {0} from result table.", item);
			}
			resultTable.RemoveColumn(item);
		}
	}

	internal static void GenerateServerRedirectedProperties(ResultTable resultTable)
	{
		if (!DoWeHaveSpContextWeb)
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium))
			{
				ULS.SendTraceTag(6111967u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "QueryTimeServerRedirectedProperties::SPContext.Current or SPContect.Current.Web is null, can't create serverredirectedurls without it");
			}
		}
		else
		{
			if (resultTable == null || resultTable.ResultRows.Count == 0 || !AreServerRedirectedPropertiesInTheResultTable(resultTable) || !CanBuildServerRedirectedProperties(resultTable))
			{
				return;
			}
			bool flag = resultTable.ContainsColumn("ServerRedirectedURL");
			bool flag2 = resultTable.ContainsColumn("ServerRedirectedPreviewURL");
			bool flag3 = resultTable.ContainsColumn("ServerRedirectedEmbedURL");
			foreach (DataRow resultRow in resultTable.ResultRows)
			{
				if (!DoesContentSupportQueryTimeServerRedirectUrls(resultRow))
				{
					continue;
				}
				string text = resultRow["SPWebUrl"] as string;
				string text2 = resultRow["UniqueId"] as string;
				string text3 = resultRow["Path"] as string;
				string text4 = null;
				if (flag)
				{
					text4 = resultRow["ServerRedirectedURL"] as string;
				}
				string text5 = null;
				if (flag2)
				{
					text5 = resultRow["ServerRedirectedPreviewURL"] as string;
				}
				string text6 = null;
				if (flag3)
				{
					text6 = resultRow["ServerRedirectedEmbedURL"] as string;
				}
				if (string.IsNullOrEmpty(text3))
				{
					if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium))
					{
						ULS.SendTraceTag(6111968u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "QueryTimeServerRedirectedProperties::Path is null or empty, can't generate serverredirectedurls without it.");
					}
					continue;
				}
				Guid result = Guid.Empty;
				if (!string.IsNullOrEmpty(text2) && !Guid.TryParse(text2, out result) && ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium))
				{
					ULS.SendTraceTag(6111969u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "QueryTimeServerRedirectedProperties::Unable to parse UniqueId as a GUID. UniqueId: '{0}'", text2);
				}
				if (string.IsNullOrEmpty(text))
				{
					text = GetSpWebUrlFromServerRedirectedUrls(text4, text5, text6);
					if (string.IsNullOrEmpty(text) && ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium))
					{
						ULS.SendTraceTag(6111970u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "QueryTimeServerRedirectedProperties::Couldn't extract SPWebUrl from any serverredirected* property for Path '{0}' and since SPWebUrl is also empty we cannot construct serverredirectedurls. RedirectedUrl: {1}, PreviewUrl: {2}, EmbedUrl: {3}", text3, text4, text5, text6);
						continue;
					}
				}
				string text7;
				try
				{
					text7 = MapToServerFileRedirect(text, result, text3);
				}
				catch (InvalidOperationException)
				{
					break;
				}
				if (flag)
				{
					UpdatePropertyValueInRow("ServerRedirectedURL", text7, resultRow);
				}
				if (flag2)
				{
					UpdatePropertyValueInRow("ServerRedirectedPreviewURL", ConvertServerRedirectedUrl(text7, SPWOPIAction.InteractivePreview), resultRow);
				}
				if (flag3)
				{
					UpdatePropertyValueInRow("ServerRedirectedEmbedURL", ConvertServerRedirectedUrl(text7, SPWOPIAction.EmbedView), resultRow);
				}
			}
		}
	}

	internal static void UpdatePropertyValueInRow(string propertyName, string propertyValue, DataRow row)
	{
		if (string.IsNullOrEmpty(propertyValue))
		{
			propertyValue = null;
		}
		try
		{
			row[propertyName] = propertyValue;
		}
		catch (ReadOnlyException)
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium))
			{
				ULS.SendTraceTag(6111971u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "QueryTimeServerRedirectedProperties::Can't update  property '{0}' with value {1} because it's ReadOnly.", propertyName, propertyValue);
			}
		}
	}

	internal static bool AreServerRedirectedPropertiesInTheResultTable(ResultTable resultTable)
	{
		if (resultTable == null || resultTable.ResultRows.Count == 0)
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(6112000u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "QueryTimeServerRedirectedProperties::ResultTable null or empty, not generating serverredirected properties.");
			}
			return false;
		}
		if (resultTable.ContainsColumn("ServerRedirectedURL") || resultTable.ContainsColumn("ServerRedirectedPreviewURL") || resultTable.ContainsColumn("ServerRedirectedEmbedURL"))
		{
			return true;
		}
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(6112001u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "QueryTimeServerRedirectedProperties::There are no serverredirectedurls in the search result, nothing to do.");
		}
		return false;
	}

	internal static bool CanBuildServerRedirectedProperties(ResultTable resultTable)
	{
		if (resultTable == null || resultTable.ResultRows.Count == 0)
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(6112002u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "QueryTimeServerRedirectedProperties::ResultTable null or empty, nothing to build serverredirectedurls from.");
			}
			return false;
		}
		if (resultTable.ContainsColumn("SPWebUrl") && resultTable.ContainsColumn("UniqueId") && resultTable.ContainsColumn("Path") && resultTable.ContainsColumn("FileType"))
		{
			return true;
		}
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium))
		{
			ULS.SendTraceTag(6112003u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "QueryTimeServerRedirectedProperties::We're missing one or more properties to construct preview properties. {0}:{1} | {2}:{3} | {4}:{5} | {6}:{7}", "SPWebUrl", resultTable.ContainsColumn("SPWebUrl"), "UniqueId", resultTable.ContainsColumn("UniqueId"), "Path", resultTable.ContainsColumn("Path"), "FileType", resultTable.ContainsColumn("FileType"));
		}
		return false;
	}

	internal static string GetSpWebUrlFromServerRedirectedUrls(string serverRedirectedUrl, string serverRedirectedPreviewUrl, string serverRedirectedEmbedUrl)
	{
		if (!string.IsNullOrEmpty(serverRedirectedUrl) && serverRedirectedUrl.Contains("/_layouts"))
		{
			return serverRedirectedUrl.Substring(0, serverRedirectedUrl.IndexOf("/_layouts", StringComparison.Ordinal));
		}
		if (!string.IsNullOrEmpty(serverRedirectedPreviewUrl) && serverRedirectedPreviewUrl.Contains("/_layouts"))
		{
			return serverRedirectedPreviewUrl.Substring(0, serverRedirectedPreviewUrl.IndexOf("/_layouts", StringComparison.Ordinal));
		}
		if (!string.IsNullOrEmpty(serverRedirectedEmbedUrl) && serverRedirectedEmbedUrl.Contains("/_layouts"))
		{
			return serverRedirectedEmbedUrl.Substring(0, serverRedirectedEmbedUrl.IndexOf("/_layouts", StringComparison.Ordinal));
		}
		return string.Empty;
	}

	internal static string ConvertServerRedirectedUrl(string redirectUrl, SPWOPIAction spwopiAction)
	{
		if (string.IsNullOrEmpty(redirectUrl) || !redirectUrl.Contains("action=default"))
		{
			return redirectUrl;
		}
		return spwopiAction switch
		{
			SPWOPIAction.InteractivePreview => redirectUrl.Replace("action=default", "action=imagepreview"), 
			SPWOPIAction.EmbedView => redirectUrl.Replace("action=default", "action=interactivepreview"), 
			_ => redirectUrl, 
		};
	}

	internal static string MapToServerFileRedirect(string spWebUrl, Guid uniqueId, string documentPath)
	{
		string text = string.Empty;
		try
		{
			using (new SPMonitoredScope("QueryTimeServerRedirectedProperties::MapToServerFileRedirectCall", TraceSeverity.Verbose))
			{
				text = SPUtility.MapToServerFileRedirect(spWebUrl, 15, documentPath, "", uniqueId, bForHtmlRender: true, -1);
				if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose))
				{
					ULS.SendTraceTag(6112004u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "QueryTimeServerRedirectedProperties::Got ServerRedirectedUrl '{0}' for SPWebUrl '{1}' UniqueId '{2}' DocumentPath '{3}'", text, spWebUrl, uniqueId, documentPath);
				}
			}
			if (string.IsNullOrEmpty(text))
			{
				return string.Empty;
			}
			if (text.StartsWith("0") || text.StartsWith("1"))
			{
				return text.Substring(1);
			}
			return text;
		}
		catch (InvalidOperationException)
		{
			ULS.SendTraceTag(6112005u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "QueryTimeServerRedirectedProperties::InvalidOperationException in MapToServerFileRedirect, likely due to missing SPWeb[.Request] object. SPWebUrl '{0}' UniqueId '{1}' DocumentPath '{2}'", spWebUrl, uniqueId, documentPath);
			throw;
		}
		catch (ThreadAbortException)
		{
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (Exception ex4)
		{
			ULS.SendTraceTag(6112006u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "QueryTimeServerRedirectedProperties::Exception in MapToServerFileRedirect: {0}", ex4);
		}
		return text;
	}

	internal static bool DoesContentSupportQueryTimeServerRedirectUrls(DataRow row)
	{
		if (row == null || row.Table == null)
		{
			return false;
		}
		bool flag = false;
		bool flag2 = false;
		if (row.Table.Columns.Contains("IsExternalContent") && row["IsExternalContent"] is bool)
		{
			flag = (bool)row["IsExternalContent"];
		}
		if (row.Table.Columns.Contains("FileType") && row["FileType"] is string)
		{
			string text = row["FileType"] as string;
			if (text.Equals("pdf", StringComparison.OrdinalIgnoreCase))
			{
				flag2 = true;
			}
		}
		if (!flag)
		{
			return !flag2;
		}
		return false;
	}

	internal static List<string> EnsurePreviewProperties(QueryProperties properties)
	{
		return EnsurePreviewProperties(properties as KeywordQueryProperties);
	}

	internal static List<string> EnsurePreviewProperties(KeywordQueryProperties keywordQueryProperties)
	{
		if (keywordQueryProperties == null)
		{
			return new List<string>();
		}
		bool flag = false;
		bool flag2 = false;
		bool flag3 = false;
		bool flag4 = false;
		bool flag5 = false;
		bool flag6 = false;
		StringEnumerator enumerator = keywordQueryProperties.SelectProperties.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				flag = flag || current.Equals("ServerRedirectedURL", StringComparison.OrdinalIgnoreCase) || current.Equals("ServerRedirectedEmbedURL", StringComparison.OrdinalIgnoreCase) || current.Equals("ServerRedirectedPreviewURL", StringComparison.OrdinalIgnoreCase);
				flag2 = flag2 || current.Equals("SPWebUrl", StringComparison.OrdinalIgnoreCase);
				flag3 = flag3 || current.Equals("UniqueId", StringComparison.OrdinalIgnoreCase);
				flag4 = flag4 || current.Equals("Path", StringComparison.OrdinalIgnoreCase);
				flag5 = flag5 || current.Equals("FileType", StringComparison.OrdinalIgnoreCase);
				flag6 = flag6 || current.Equals("IsExternalContent", StringComparison.OrdinalIgnoreCase);
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
		if (!flag)
		{
			return new List<string>();
		}
		List<string> list = new List<string>();
		if (!flag2)
		{
			keywordQueryProperties.SelectProperties.Add("SPWebUrl");
			list.Add("SPWebUrl");
		}
		if (!flag3)
		{
			keywordQueryProperties.SelectProperties.Add("UniqueId");
			list.Add("UniqueId");
		}
		if (!flag4)
		{
			keywordQueryProperties.SelectProperties.Add("Path");
			list.Add("Path");
		}
		if (!flag5)
		{
			keywordQueryProperties.SelectProperties.Add("FileType");
			list.Add("FileType");
		}
		if (!flag6)
		{
			keywordQueryProperties.SelectProperties.Add("IsExternalContent");
			list.Add("IsExternalContent");
		}
		return list;
	}

	private static void CheckIsRankDetailQuery(QueryProperties properties)
	{
		if (!(properties is KeywordQueryProperties keywordQueryProperties))
		{
			return;
		}
		if (keywordQueryProperties._Properties != null && keywordQueryProperties._Properties.InternalStorage != null)
		{
			keywordQueryProperties._Properties.InternalStorage.Remove("rankdetail");
		}
		StringEnumerator enumerator = keywordQueryProperties.SelectProperties.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				if (!current.Equals("rankdetail", StringComparison.OrdinalIgnoreCase))
				{
					continue;
				}
				keywordQueryProperties._Properties["rankdetail"] = false;
				keywordQueryProperties.RemainingDeserializationSkips = -1;
				if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose))
				{
					ULS.SendTraceTag(2478242u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "RankDetail query detected, checking access rights.");
				}
				if (!(properties.PartitionId != Guid.Empty))
				{
					break;
				}
				SPSite sourceSite = new SPSite(properties.SiteId);
				try
				{
					string currentUser = sourceSite.RootWeb.CurrentUser.LoginName;
					bool tenantAccess = false;
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						CheckTenantAdminAccess(sourceSite, currentUser, out tenantAccess);
					});
					if (tenantAccess)
					{
						if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose))
						{
							ULS.SendTraceTag(2478243u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Tenant admin: access granted.");
						}
						keywordQueryProperties._Properties["rankdetail"] = true;
					}
					break;
				}
				finally
				{
					if (sourceSite != null)
					{
						((IDisposable)sourceSite).Dispose();
					}
				}
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
	}

	private static void CheckTenantAdminAccess(SPSite sourceSite, string currentUser, out bool tenantAccess)
	{
		tenantAccess = false;
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		try
		{
			try
			{
				Uri uri = new Uri(sourceSite.Url);
				string[] array = uri.Host.Split('.');
				array[0] += "-admin";
				UriBuilder uriBuilder = new UriBuilder(uri.Scheme, string.Join(".", array));
				SPSite sPSite = new SPSite(uriBuilder.Uri.ToString());
				if (sPSite.AdministrationSiteType == SPAdministrationSiteType.TenantAdministration)
				{
					tenantAccess = sPSite.RootWeb.DoesUserHavePermissions(currentUser, SPBasePermissions.ViewPages);
					return;
				}
			}
			catch (UriFormatException)
			{
			}
			catch (InvalidOperationException)
			{
			}
			catch (FileNotFoundException)
			{
			}
			IEnumerator<SPSite> typedEnumerator = sourceSite.SiteSubscription.Sites.GetTypedEnumerator<SPSite>();
			while (typedEnumerator.MoveNext())
			{
				using SPSite sPSite2 = typedEnumerator.Current;
				if (sPSite2.AdministrationSiteType == SPAdministrationSiteType.TenantAdministration && sPSite2.RootWeb.DoesUserHavePermissions(currentUser, SPBasePermissions.ViewPages))
				{
					tenantAccess = true;
					break;
				}
			}
		}
		finally
		{
			stopwatch.Stop();
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(6136725u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, $"Checking tenant admin access took {stopwatch.ElapsedMilliseconds} ms");
			}
		}
	}

	public Microsoft.Office.Server.Search.Query.PropertyInformation[] GetProperties(QueryProperties properties)
	{
		VariantConfigurationSnapshot newSnapshot = VariantConfiguration.GetNewSnapshot();
		UpdateQueryProperties(properties, newSnapshot);
		return DoWebServiceBackedOperation("GetProperties", (ISearchServiceApplication serviceApplication) => serviceApplication.GetProperties(properties));
	}

	public ScopeInformation[] GetScopes(QueryProperties properties)
	{
		VariantConfigurationSnapshot newSnapshot = VariantConfiguration.GetNewSnapshot();
		UpdateQueryProperties(properties, newSnapshot);
		return DoWebServiceBackedOperation("GetScopes", (ISearchServiceApplication serviceApplication) => serviceApplication.GetScopes(properties));
	}

	public HighlightedString HighlightStringValue(QueryProperties properties, string strValue, bool fLastTermByPrefix)
	{
		VariantConfigurationSnapshot newSnapshot = VariantConfiguration.GetNewSnapshot();
		UpdateQueryProperties(properties, newSnapshot);
		return DoWebServiceBackedOperation("HighlightStringValue", (ISearchServiceApplication serviceApplication) => serviceApplication.HighlightStringValue(properties, strValue, fLastTermByPrefix));
	}

	public HighlightedString HighlightStringValueQuerySuggestions(QueryProperties properties, string strValue, bool fLastTermByPrefix)
	{
		VariantConfigurationSnapshot newSnapshot = VariantConfiguration.GetNewSnapshot();
		UpdateQueryProperties(properties, newSnapshot);
		return DoWebServiceBackedOperation("HighlightStringValueQuerySuggestions", (ISearchServiceApplication serviceApplication) => serviceApplication.HighlightStringValueQuerySuggestions(properties, strValue, fLastTermByPrefix));
	}

	public StringCollection GetQuerySuggestions(QueryProperties properties, int iNumberOfSuggestions, bool fPreQuerySuggestions, bool fHitHighlighting, bool fCapitalizeFirstLetters)
	{
		VariantConfigurationSnapshot newSnapshot = VariantConfiguration.GetNewSnapshot();
		UpdateQueryProperties(properties, newSnapshot);
		return DoWebServiceBackedOperation("GetQuerySuggestions", delegate(ISearchServiceApplication serviceApplication)
		{
			QuerySuggestionResults querySuggestionsWithResults = serviceApplication.GetQuerySuggestionsWithResults(properties, iNumberOfSuggestions, 0, fPreQuerySuggestions, fHitHighlighting, fCapitalizeFirstLetters, fPrefixMatchAllTerms: false);
			StringCollection stringCollection = new StringCollection();
			QuerySuggestionQuery[] queries = querySuggestionsWithResults.Queries;
			for (int i = 0; i < queries.Length; i++)
			{
				stringCollection.Add(queries[i].Query);
			}
			return stringCollection;
		});
	}

	public QuerySuggestionResults GetQuerySuggestionsWithResults(QueryProperties properties, int iNumberOfQuerySuggestions, int iNumberOfResultSuggestions, bool fPreQuerySuggestions, bool fHitHighlighting, bool fCapitalizeFirstLetters, bool fPrefixMatchAllTerms)
	{
		VariantConfigurationSnapshot newSnapshot = VariantConfiguration.GetNewSnapshot();
		UpdateQueryProperties(SsaOperationFlags.ImsOperation, properties, newSnapshot);
		SearchServiceApplication._ImsQueryInternalType imsQueryInternalType = CreateImsQueryInternal();
		if (imsQueryInternalType != null)
		{
			if (properties.RemainingDeserializationSkips == 2)
			{
				properties.RemainingDeserializationSkips = 1;
			}
			try
			{
				return imsQueryInternalType.GetQuerySuggestionsWithResults(properties, iNumberOfQuerySuggestions, iNumberOfResultSuggestions, fPreQuerySuggestions, fHitHighlighting, fCapitalizeFirstLetters, fPrefixMatchAllTerms);
			}
			catch (SPException innerEx)
			{
				throw new InternalQueryErrorException(innerEx);
			}
		}
		return DoImsServiceBackedOperation("GetQuerySuggestionsWithResults", (ISearchServiceApplication serviceApplication) => serviceApplication.GetQuerySuggestionsWithResults(properties, iNumberOfQuerySuggestions, iNumberOfResultSuggestions, fPreQuerySuggestions, fHitHighlighting, fCapitalizeFirstLetters, fPrefixMatchAllTerms));
	}

	public QueryAutoCompletionResults GetQueryCompletions(QueryProperties properties, int numberOfCompletions, string sources, int cursorPosition)
	{
		VariantConfigurationSnapshot newSnapshot = VariantConfiguration.GetNewSnapshot();
		UpdateQueryProperties(SsaOperationFlags.ImsOperation, properties, newSnapshot);
		SearchServiceApplication._ImsQueryInternalType imsQueryInternalType = CreateImsQueryInternal();
		if (imsQueryInternalType != null)
		{
			if (properties.RemainingDeserializationSkips == 2)
			{
				properties.RemainingDeserializationSkips = 1;
			}
			try
			{
				return imsQueryInternalType.GetQueryCompletions(properties, numberOfCompletions, sources, cursorPosition);
			}
			catch (SPException innerEx)
			{
				throw new InternalQueryErrorException(innerEx);
			}
		}
		return DoImsServiceBackedOperation("GetQueryCompletions", (ISearchServiceApplication serviceApplication) => serviceApplication.GetQueryCompletions(properties, numberOfCompletions, sources, cursorPosition));
	}

	public int[] GetClickFrequenciesForUrl(string url, DateTime referenceDate)
	{
		return DoWebServiceBackedOperation("GetClickFrequenciesForUrl", (ISearchServiceApplication serviceApplication) => serviceApplication.GetClickFrequenciesForUrl(url, referenceDate));
	}

	public string[] GetTopQueryStringsForUrl(string url, int topCount)
	{
		return DoWebServiceBackedOperation("GetTopQueryStringsForUrl", (ISearchServiceApplication serviceApplication) => serviceApplication.GetTopQueryStringsForUrl(url, topCount));
	}

	[Obsolete("RecordPageClick should be used instead.")]
	public void RecordClick(QueryInfo Info)
	{
		DoWebServiceBackedOperation("RecordClick", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.RecordClick(Info);
			return 1;
		});
	}

	public void RecordPageClick(QueryLogPageClick click, QueryLogImmediacyInfo immediacy)
	{
		DoWebServiceBackedOperation("RecordPageClick", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.RecordPageClick(click, immediacy);
			return 1;
		});
	}

	public SearchServiceApplicationInfo GetSearchServiceApplicationInfo()
	{
		return DoWebServiceBackedOperation("GetSearchServiceApplicationInfo", asService: true, (ISearchServiceApplication serviceApplication) => serviceApplication.GetSearchServiceApplicationInfo());
	}

	public bool RecordUIQueryDoneEvent(UIQueryLatencyDataBuffer buffer)
	{
		return DoWebServiceBackedOperation("RecordUIQueryDone", (ISearchServiceApplication serviceApplication) => ((ISearchHealthMonitoringServiceApplication)serviceApplication)?.RecordUIQueryDoneEvent(buffer) ?? false);
	}

	public bool RecordWebPartQueryDoneEvent(WebPartQueryLatencyDataBuffer buffer)
	{
		return DoWebServiceBackedOperation("RecordWebPartQueryDone", (ISearchServiceApplication serviceApplication) => ((ISearchHealthMonitoringServiceApplication)serviceApplication)?.RecordWebPartQueryDoneEvent(buffer) ?? false);
	}

	public bool RecordOMQueryDoneEvent(OMQueryLatencyDataBuffer buffer)
	{
		return DoWebServiceBackedOperation("RecordOMQueryDone", (ISearchServiceApplication serviceApplication) => ((ISearchHealthMonitoringServiceApplication)serviceApplication)?.RecordOMQueryDoneEvent(buffer) ?? false);
	}

	public bool RecordQueryErrorEvent(QueryErrorDataBuffer buffer)
	{
		return DoWebServiceBackedOperation("RecordQueryError", (ISearchServiceApplication serviceApplication) => ((ISearchHealthMonitoringServiceApplication)serviceApplication)?.RecordQueryErrorEvent(buffer) ?? false);
	}

	public QueryHealthMonitoringSettings GetQueryHealthMonitoringSettings(string component)
	{
		return DoWebServiceBackedOperation("GetQueryHealthMonitoringSettings", (ISearchServiceApplication serviceApplication) => serviceApplication.GetQueryHealthMonitoringSettings(component));
	}

	public Dictionary<string, QueryHealthMonitoringSettings> GetQueryHealthMonitoringSettingsForComponents(string[] components)
	{
		return DoWebServiceBackedOperation("GetQueryHealthMonitoringSettingsForComponents", (ISearchServiceApplication serviceApplication) => serviceApplication.GetQueryHealthMonitoringSettingsForComponents(components));
	}

	public DataTable GetListCrawlInfo(Guid tenantId, string listUrl)
	{
		using (SPSite sPSite = new SPSite(listUrl))
		{
			using SPWeb sPWeb = sPSite.OpenWeb();
			SPList list = sPWeb.GetList(listUrl);
			if (!list.DoesUserHavePermissions(SPBasePermissions.ManageLists))
			{
				ULS.SendTraceTag(1975264u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, $"GetListCrawlInfo: Unauthorized Access, user has no rights to call this method. Requested Url: {listUrl}, tenantId: {tenantId}");
				SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
			}
		}
		return DoWebServiceBackedOperation("GetListCrawlInfo", (ISearchServiceApplication serviceApplication) => serviceApplication.GetListCrawlInfo(tenantId, listUrl));
	}

	public DataTable GetCrawledUrls(Guid? tenantId, bool getCountOnly, long maxRows, string queryString, bool isLike, int contentSourceID, int errorLevel, int errorID, DateTime startDateTime, DateTime endDateTime)
	{
		if (!tenantId.HasValue)
		{
			WindowsIdentity current = WindowsIdentity.GetCurrent();
			ULS.SendTraceTag(2392467u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "GetCrawledUrls: Requesting access to crawl log for all tenants as {0} with query string {1} and error level {2}", current.Name, queryString, errorLevel);
			ValidateUserInProcessGroup();
		}
		return DoWebServiceBackedOperation("GetCrawledUrls", (ISearchServiceApplication serviceApplication) => serviceApplication.GetCrawledUrls(tenantId, getCountOnly, maxRows, queryString, isLike, contentSourceID, errorLevel, errorID, startDateTime, endDateTime));
	}

	public List<string> RemoveDocumentsFromSearchResults(Guid tenantID, List<string> urlsToRemove)
	{
		return DoWebServiceBackedOperation("RemoveDocumentsFromSearchResults", (ISearchServiceApplication serviceApplication) => serviceApplication.RemoveDocumentsFromSearchResults(tenantID, urlsToRemove));
	}

	public List<string> CheckURLsToRemove(Guid tenantID, List<string> urlsToRemove)
	{
		return DoWebServiceBackedOperation("CheckURLsToRemove", (ISearchServiceApplication serviceApplication) => serviceApplication.CheckURLsToRemove(tenantID, urlsToRemove));
	}

	public Dictionary<int, string> GetDocIDsToRemove(Guid tenantID, List<string> urlsToRemove)
	{
		return DoWebServiceBackedOperation("GetDocIDsToRemove", (ISearchServiceApplication serviceApplication) => serviceApplication.GetDocIDsToRemove(tenantID, urlsToRemove));
	}

	public List<int> CheckIfItemsRemoved(Guid tenantID, List<int> itemsToRemove)
	{
		return DoWebServiceBackedOperation("CheckIfItemsRemoved", (ISearchServiceApplication serviceApplication) => serviceApplication.CheckIfItemsRemoved(tenantID, itemsToRemove));
	}

	public void UpdateCrawlLogPrincipal(Guid tenantId, List<string> newUsers, List<string> deletedUsers)
	{
		if ((newUsers == null || newUsers.Count == 0) && (deletedUsers == null || deletedUsers.Count == 0))
		{
			ULS.SendTraceTag(2148053u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "UpdateCrawlLogPrincipal in SSAProxy: newUsers and deletedUsers is null or empty. So not updating the crawllog permissions.");
			return;
		}
		DoWebServiceBackedOperation("UpdateCrawlLogPrincipal", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.UpdateCrawlLogPrincipal(tenantId, newUsers, deletedUsers);
			return 1;
		});
	}

	public List<string> GetCrawlLogPrincipal(Guid tenantId)
	{
		return DoWebServiceBackedOperation("Principle", (ISearchServiceApplication serviceApplication) => serviceApplication.GetCrawlLogPrincipal(tenantId));
	}

	public PopularQueriesExportResults GetPopularQueries(int startQuery, int batchSize, SearchObjectOwner webOwner, SourceRecord source, DateTime timeStamp)
	{
		return DoWebServiceBackedOperation("GetPopularQueries", (ISearchServiceApplication serviceApplication) => serviceApplication.GetPopularQueries(startQuery, batchSize, webOwner, source, timeStamp));
	}

	public int ImportPopularQueries(SearchObjectOwner webOwner, SourceRecord source, List<PopularQuery> queries, int ownerVolume)
	{
		return DoWebServiceBackedOperation("ImportPopularQueries", (ISearchServiceApplication serviceApplication) => serviceApplication.ImportPopularQueries(webOwner, source, queries, ownerVolume));
	}

	public void GetMaxNumberRefinersLimits(out int warningLimit, out int errorLimit)
	{
		int tmpSoftLimit = -1;
		int tmpHardLimit = -1;
		DoWebServiceBackedOperation("GetMaxNumberRefinersLimits", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.GetMaxNumberRefinersLimits(out tmpSoftLimit, out tmpHardLimit);
			return 1;
		});
		warningLimit = tmpSoftLimit;
		errorLimit = tmpHardLimit;
	}

	public List<QueryParameterSpecification> GetQueryParameterSpecification(SearchObjectFilter filter)
	{
		return DoWebServiceBackedOperation("GetQueryParameterSpecification", (ISearchServiceApplication serviceApplication) => serviceApplication.GetQueryParameterSpecification(filter));
	}

	public List<QueryParameterSpecification> GetUpdatedQueryParameterSpecifications(List<Guid> owners, DateTime fromTimestamp)
	{
		return DoWebServiceBackedOperation("GetUpdatedQueryParameterSpecifications", (ISearchServiceApplication serviceApplication) => serviceApplication.GetUpdatedQueryParameterSpecifications(owners, fromTimestamp));
	}

	public List<int> GetSharePointContentSources()
	{
		ValidateUserInProcessGroup();
		return DoWebServiceBackedOperation("GetSharePointContentSources", (ISearchServiceApplication serviceApplication) => serviceApplication.GetSharePointContentSources());
	}

	public List<RankingModel> GetAllRankingModels(SearchObjectOwner searchObjectOwner, bool includeDrafts)
	{
		return DoWebServiceBackedOperationRankTuner("GetAllRankingModels", (ISearchServiceApplication serviceApplication) => serviceApplication.GetAllRankingModels(searchObjectOwner, includeDrafts));
	}

	public TunableRankingModel GetTunableModelDetails(SearchObjectOwner searchObjectOwner, Guid modelId)
	{
		return DoWebServiceBackedOperationRankTuner("GetTunableModelDetails", (ISearchServiceApplication serviceApplication) => serviceApplication.GetTunableModelDetails(searchObjectOwner, modelId));
	}

	public int SetTunableModelDetails(SearchObjectOwner searchObjectOwner, TunableRankingModel trm)
	{
		return DoWebServiceBackedOperationRankTuner("SetTunableModelDetails", (ISearchServiceApplication serviceApplication) => serviceApplication.SetTunableModelDetails(searchObjectOwner, trm));
	}

	public bool IsManuallyTunableModel(SearchObjectOwner searchObjectOwner, Guid modelId)
	{
		return DoWebServiceBackedOperationRankTuner("IsManuallyTunableModel", (ISearchServiceApplication serviceApplication) => serviceApplication.IsManuallyTunableModel(searchObjectOwner, modelId));
	}

	public int CopyModelForTuning(SearchObjectOwner searchObjectOwner, Guid baseModelId, Guid newModelId, Guid newDraftModelId, Guid sourceId, string newModelName, bool restrictToLinear)
	{
		return DoWebServiceBackedOperationRankTuner("CopyModelForTuning", (ISearchServiceApplication serviceApplication) => serviceApplication.CopyModelForTuning(searchObjectOwner, baseModelId, newModelId, newDraftModelId, sourceId, newModelName, restrictToLinear));
	}

	public int SaveTuningModel(SearchObjectOwner searchObjectOwner, Guid modelId, Guid draftModelId, string modelName, bool restrictToLinear)
	{
		return DoWebServiceBackedOperationRankTuner("SaveTuningModel", (ISearchServiceApplication serviceApplication) => serviceApplication.SaveTuningModel(searchObjectOwner, modelId, draftModelId, modelName, restrictToLinear));
	}

	public int CreateDraftModelForTuning(SearchObjectOwner searchObjectOwner, Guid modelId, Guid newDraftModelId, bool restrictToLinear)
	{
		return DoWebServiceBackedOperationRankTuner("CreateDraftModelForTuning", (ISearchServiceApplication serviceApplication) => serviceApplication.CreateDraftModelForTuning(searchObjectOwner, modelId, newDraftModelId, restrictToLinear));
	}

	public int DeleteDraftTuningModel(SearchObjectOwner searchObjectOwner, Guid modelId)
	{
		return DoWebServiceBackedOperationRankTuner("DeleteDraftTuningModel", (ISearchServiceApplication serviceApplication) => serviceApplication.DeleteDraftTuningModel(searchObjectOwner, modelId));
	}

	public int BeginTuningSession(SearchObjectOwner searchObjectOwner, Guid draftModelId)
	{
		return DoWebServiceBackedOperationRankTuner("BeginTuningSession", (ISearchServiceApplication serviceApplication) => serviceApplication.BeginTuningSession(searchObjectOwner, draftModelId));
	}

	public bool VerifyTuningSession(SearchObjectOwner searchObjectOwner, Guid draftModelId, int sessionId)
	{
		return DoWebServiceBackedOperationRankTuner("VerifyTuningSession", (ISearchServiceApplication serviceApplication) => serviceApplication.VerifyTuningSession(searchObjectOwner, draftModelId, sessionId));
	}

	public int DeleteTuningModel(SearchObjectOwner searchObjectOwner, Guid modelId)
	{
		return DoWebServiceBackedOperationRankTuner("DeleteTuningModel", (ISearchServiceApplication serviceApplication) => serviceApplication.DeleteTuningModel(searchObjectOwner, modelId));
	}

	public int CreateOrUpdateQuerySet(SearchObjectOwner searchObjectOwner, int querySetId, string querySetName, Guid modelId)
	{
		return DoWebServiceBackedOperationRankTuner("CreateOrUpdateQuerySet", (ISearchServiceApplication serviceApplication) => serviceApplication.CreateOrUpdateQuerySet(searchObjectOwner, querySetId, querySetName, modelId));
	}

	public int DeleteQuerySet(SearchObjectOwner searchObjectOwner, int querySetId)
	{
		return DoWebServiceBackedOperationRankTuner("DeleteQuerySet", (ISearchServiceApplication serviceApplication) => serviceApplication.DeleteQuerySet(searchObjectOwner, querySetId));
	}

	public List<QuerySet> GetAllQuerySets(SearchObjectOwner searchObjectOwner, Guid rankingModelId)
	{
		return DoWebServiceBackedOperationRankTuner("GetAllQuerySets", (ISearchServiceApplication serviceApplication) => serviceApplication.GetAllQuerySets(searchObjectOwner, rankingModelId));
	}

	public List<StaticFeature> TunableStaticFeaturesInDB(SearchObjectOwner searchObjectOwner, bool includeExotic)
	{
		return DoWebServiceBackedOperationRankTuner("TunableStaticFeaturesInDB", (ISearchServiceApplication serviceApplication) => serviceApplication.TunableStaticFeaturesInDB(searchObjectOwner, includeExotic));
	}

	public List<DynamicFeature> TunableDynamicFeaturesInDB(SearchObjectOwner searchObjectOwner, bool includeExotic)
	{
		return DoWebServiceBackedOperationRankTuner("TunableDynamicFeaturesInDB", (ISearchServiceApplication serviceApplication) => serviceApplication.TunableDynamicFeaturesInDB(searchObjectOwner, includeExotic));
	}

	public Dictionary<int, string> PidToFriendlyNameMap(SearchObjectOwner searchObjectOwner)
	{
		return DoWebServiceBackedOperationRankTuner("PidToFriendlyNameMap", (ISearchServiceApplication serviceApplication) => serviceApplication.PidToFriendlyNameMap(searchObjectOwner));
	}

	public Dictionary<string, int> FriendlyNameToPidMap(SearchObjectOwner searchObjectOwner)
	{
		return DoWebServiceBackedOperationRankTuner("FriendlyNameToPidMap", (ISearchServiceApplication serviceApplication) => serviceApplication.FriendlyNameToPidMap(searchObjectOwner));
	}

	public List<StaticFeature> TunableStaticFeaturesInModel(SearchObjectOwner searchObjectOwner, Guid modelId, bool restrictToLinear)
	{
		return DoWebServiceBackedOperationRankTuner("TunableStaticFeaturesInModel", (ISearchServiceApplication serviceApplication) => serviceApplication.TunableStaticFeaturesInModel(searchObjectOwner, modelId, restrictToLinear));
	}

	public List<DynamicFeature> TunableDynamicFeaturesInModel(SearchObjectOwner searchObjectOwner, Guid modelId, bool restrictToLinear)
	{
		return DoWebServiceBackedOperationRankTuner("TunableDynamicFeaturesInModel", (ISearchServiceApplication serviceApplication) => serviceApplication.TunableDynamicFeaturesInModel(searchObjectOwner, modelId, restrictToLinear));
	}

	public List<TuningQuery> SampleQueriesForTuning(SearchObjectOwner searchObjectOwner, QuerySetConstructionMethods samplingMethod, int numQueries, Guid sourceId)
	{
		return DoWebServiceBackedOperationRankTuner("SampleQueriesForTuning", (ISearchServiceApplication serviceApplication) => serviceApplication.SampleQueriesForTuning(searchObjectOwner, samplingMethod, numQueries, sourceId));
	}

	public List<TuningQuery> GetQueriesInQuerySet(SearchObjectOwner searchObjectOwner, int querySetId)
	{
		return DoWebServiceBackedOperationRankTuner("GetQueriesInQuerySet", (ISearchServiceApplication serviceApplication) => serviceApplication.GetQueriesInQuerySet(searchObjectOwner, querySetId));
	}

	public int AddQueryToQuerySet(SearchObjectOwner searchObjectOwner, int querySetId, string userQuery)
	{
		return DoWebServiceBackedOperationRankTuner("AddQueryToQuerySet", (ISearchServiceApplication serviceApplication) => serviceApplication.AddQueryToQuerySet(searchObjectOwner, querySetId, userQuery));
	}

	public int DeleteQueryFromSet(SearchObjectOwner searchObjectOwner, int querySetId, string userQuery)
	{
		return DoWebServiceBackedOperationRankTuner("DeleteQueryFromSet", (ISearchServiceApplication serviceApplication) => serviceApplication.DeleteQueryFromSet(searchObjectOwner, querySetId, userQuery));
	}

	public int AddTuningDocument(SearchObjectOwner searchObjectOwner, string Url)
	{
		return DoWebServiceBackedOperationRankTuner("AddTuningDocument", (ISearchServiceApplication serviceApplication) => serviceApplication.AddTuningDocument(searchObjectOwner, Url));
	}

	public int AddSingleJudgementForQuery(SearchObjectOwner searchObjectOwner, string userQuery, string Url, short LabelId)
	{
		return DoWebServiceBackedOperationRankTuner("AddSingleJudgementForQuery", (ISearchServiceApplication serviceApplication) => serviceApplication.AddSingleJudgementForQuery(searchObjectOwner, userQuery, Url, LabelId));
	}

	public int AddSingleJudgementForTuningQuery(SearchObjectOwner searchObjectOwner, int QueryId, int DocId, short LabelId)
	{
		return DoWebServiceBackedOperationRankTuner("AddSingleJudgementForQuery", (ISearchServiceApplication serviceApplication) => serviceApplication.AddSingleJudgementForTuningQuery(searchObjectOwner, QueryId, DocId, LabelId));
	}

	public int AddJudgementsForQuery(SearchObjectOwner searchObjectOwner, TuningQuery queryWithJudgements)
	{
		return DoWebServiceBackedOperationRankTuner("AddJudgementsForQuery", (ISearchServiceApplication serviceApplication) => serviceApplication.AddJudgementsForQuery(searchObjectOwner, queryWithJudgements));
	}

	public List<JudgedDocument> GetJudgementsForTuningQuery(SearchObjectOwner searchObjectOwner, int QueryId)
	{
		return DoWebServiceBackedOperationRankTuner("GetJudgementsForTuningQuery", (ISearchServiceApplication serviceApplication) => serviceApplication.GetJudgementsForTuningQuery(searchObjectOwner, QueryId));
	}

	public List<JudgedDocument> GetJudgementsForQuery(SearchObjectOwner searchObjectOwner, string query)
	{
		return DoWebServiceBackedOperationRankTuner("GetJudgementsForQuery", (ISearchServiceApplication serviceApplication) => serviceApplication.GetJudgementsForQuery(searchObjectOwner, query));
	}

	public Dictionary<int, double> GetAggregateMetricsForModel(SearchObjectOwner searchObjectOwner, Guid rankingModelId, DisplayMetrics MetricType)
	{
		return DoWebServiceBackedOperationRankTuner("GetAggregateMetricsForModel", (ISearchServiceApplication serviceApplication) => serviceApplication.GetAggregateMetricsForModel(searchObjectOwner, rankingModelId, MetricType));
	}

	public Dictionary<int, double> GetQueryLevelMetricsForModel(SearchObjectOwner searchObjectOwner, Guid rankingModelId, int QuerySetId, DisplayMetrics MetricType)
	{
		return DoWebServiceBackedOperationRankTuner("GetQueryLevelMetricsForModel", (ISearchServiceApplication serviceApplication) => serviceApplication.GetQueryLevelMetricsForModel(searchObjectOwner, rankingModelId, QuerySetId, MetricType));
	}

	public int LogEvaluation(SearchObjectOwner searchObjectOwner, Guid ModelId, int QueryId, DisplayMetrics MetricType, double Value)
	{
		return DoWebServiceBackedOperationRankTuner("LogEvaluation", (ISearchServiceApplication serviceApplication) => serviceApplication.LogEvaluation(searchObjectOwner, ModelId, QueryId, MetricType, Value));
	}

	public int LogEvaluationRun(SearchObjectOwner searchObjectOwner, Guid ModelId, int QuerySetId, DisplayMetrics MetricType, double Value)
	{
		return DoWebServiceBackedOperationRankTuner("LogEvaluationRun", (ISearchServiceApplication serviceApplication) => serviceApplication.LogEvaluationRun(searchObjectOwner, ModelId, QuerySetId, MetricType, Value));
	}

	public int CreateModel(SearchObjectOwner searchObjectOwner, Guid rankingModelId, Guid modelSource, string modelName, string modelDescription, List<StaticFeature> staticFeatures, List<DynamicFeature> dynamicFeatures, List<double> secondLayerWeights, List<double> secondLayerThresholds, double defaultWeight)
	{
		return DoWebServiceBackedOperationRankTuner("CreateModel", (ISearchServiceApplication serviceApplication) => serviceApplication.CreateModel(searchObjectOwner, rankingModelId, modelSource, modelName, modelDescription, staticFeatures, dynamicFeatures, secondLayerWeights, secondLayerThresholds, defaultWeight));
	}

	public Features SetupRequiredTuningFeatures(SearchObjectOwner searchObjectOwner, List<StaticFeature> staticFeatures, List<DynamicFeature> dynamicFeatures)
	{
		return DoWebServiceBackedOperationRankTuner("SetupRequiredTuningFeatures", (ISearchServiceApplication serviceApplication) => serviceApplication.SetupRequiredTuningFeatures(searchObjectOwner, staticFeatures, dynamicFeatures));
	}

	public Features GetFeaturesFromDB(SearchObjectOwner searchObjectOwner)
	{
		return DoWebServiceBackedOperationRankTuner("GetFeaturesFromDB", (ISearchServiceApplication serviceApplication) => serviceApplication.GetFeaturesFromDB(searchObjectOwner));
	}

	public Fields GetFieldsFromDB(SearchObjectOwner searchObjectOwner)
	{
		return DoWebServiceBackedOperationRankTuner("GetFieldsFromDB", (ISearchServiceApplication serviceApplication) => serviceApplication.GetFieldsFromDB(searchObjectOwner));
	}

	public int LogFeatureVectorForQDoc(SearchObjectOwner searchObjectOwner, int QueryId, int DocId, string rankLogXML, List<StaticFeature> staticFeaturesBeingExtracted, List<DynamicFeature> dynamicFeaturesBeingExtracted)
	{
		return DoWebServiceBackedOperationRankTuner("LogFeatureVectorForQDoc", (ISearchServiceApplication serviceApplication) => serviceApplication.LogFeatureVectorForQDoc(searchObjectOwner, QueryId, DocId, rankLogXML, staticFeaturesBeingExtracted, dynamicFeaturesBeingExtracted));
	}

	public Dictionary<int, double> GetStaticFeaturesForDoc(SearchObjectOwner searchObjectOwner, int DocId)
	{
		return DoWebServiceBackedOperationRankTuner("GetStaticFeaturesForDoc", (ISearchServiceApplication serviceApplication) => serviceApplication.GetStaticFeaturesForDoc(searchObjectOwner, DocId));
	}

	public Dictionary<int, double> GetDynamicFeaturesForQDoc(SearchObjectOwner searchObjectOwner, int QueryId, int DocId)
	{
		return DoWebServiceBackedOperationRankTuner("GetDynamicFeaturesForQDoc", (ISearchServiceApplication serviceApplication) => serviceApplication.GetDynamicFeaturesForQDoc(searchObjectOwner, QueryId, DocId));
	}

	public Fields SetupRequiredTuningFields(SearchObjectOwner searchObjectOwner, List<DynamicFeature> dynamicFeatures)
	{
		return DoWebServiceBackedOperationRankTuner("SetupRequiredTuningFields", (ISearchServiceApplication serviceApplication) => serviceApplication.SetupRequiredTuningFields(searchObjectOwner, dynamicFeatures));
	}

	public int GetIdForContextKey(SearchObjectOwner searchObjectOwner, string ContextName)
	{
		return DoWebServiceBackedOperationRankTuner("GetIdForContextKey", (ISearchServiceApplication serviceApplication) => serviceApplication.GetIdForContextKey(searchObjectOwner, ContextName));
	}

	public int AddContextValueFromIdForTuningQuery(SearchObjectOwner searchObjectOwner, int QueryId, int ContextId, string ContextVal)
	{
		return DoWebServiceBackedOperationRankTuner("AddContextValueFromIdForTuningQuery", (ISearchServiceApplication serviceApplication) => serviceApplication.AddContextValueFromIdForTuningQuery(searchObjectOwner, QueryId, ContextId, ContextVal));
	}

	public int AddContextValueFromKeyForTuningQuery(SearchObjectOwner searchObjectOwner, int QueryId, string ContextKey, string ContextVal)
	{
		return DoWebServiceBackedOperationRankTuner("AddContextValueFromKeyForTuningQuery", (ISearchServiceApplication serviceApplication) => serviceApplication.AddContextValueFromKeyForTuningQuery(searchObjectOwner, QueryId, ContextKey, ContextVal));
	}

	public List<TuningQueryContext> GetContextValuesForTuningQuery(SearchObjectOwner searchObjectOwner, int QueryId)
	{
		return DoWebServiceBackedOperationRankTuner("GetContextValuesForQuery", (ISearchServiceApplication serviceApplication) => serviceApplication.GetContextValuesForTuningQuery(searchObjectOwner, QueryId));
	}

	public List<TuningQueryContext> PickContextValuesForQuery(SearchObjectOwner searchObjectOwner, string UserQuery)
	{
		return DoWebServiceBackedOperationRankTuner("PickContextValuesForQuery", (ISearchServiceApplication serviceApplication) => serviceApplication.PickContextValuesForQuery(searchObjectOwner, UserQuery));
	}

	public TuningQuery GetTuningQuery(SearchObjectOwner searchObjectOwner, int QueryId)
	{
		return DoWebServiceBackedOperationRankTuner("GetTuningQuery", (ISearchServiceApplication serviceApplication) => serviceApplication.GetTuningQuery(searchObjectOwner, QueryId));
	}

	public JudgedDocument GetTuningDocument(SearchObjectOwner searchObjectOwner, int DocId)
	{
		return DoWebServiceBackedOperationRankTuner("GetTuningDocument", (ISearchServiceApplication serviceApplication) => serviceApplication.GetTuningDocument(searchObjectOwner, DocId));
	}

	public QuerySet AddSetForClicksOnHeadQueries(SearchObjectOwner searchObjectOwner, Guid rankingModelId, Guid sourceId)
	{
		return DoWebServiceBackedOperationRankTuner("AddSetForClicksOnHeadQueries", (ISearchServiceApplication serviceApplication) => serviceApplication.AddSetForClicksOnHeadQueries(searchObjectOwner, rankingModelId, sourceId));
	}

	public QueryRuleCollection GetQueryRules(SearchObjectFilter queryRuleFilter)
	{
		return DoWebServiceBackedOperation("GetQueryRules", delegate(ISearchServiceApplication serviceApplication)
		{
			QueryRuleCollection queryRules = serviceApplication.GetQueryRules(queryRuleFilter);
			AdjustQueryRuleCollection(queryRuleFilter, queryRules);
			return queryRules;
		});
	}

	public QueryRuleCollection GetQueryRulesBatched(SearchObjectFilter queryRuleFilter, int batchSize, int start, out int totalRules)
	{
		int totalRulesReturnValue = 0;
		QueryRuleCollection result = DoWebServiceBackedOperation("GetQueryRulesBatched", delegate(ISearchServiceApplication serviceApplication)
		{
			QueryRuleCollection queryRulesBatched = serviceApplication.GetQueryRulesBatched(queryRuleFilter, batchSize, start, out totalRulesReturnValue);
			AdjustQueryRuleCollection(queryRuleFilter, queryRulesBatched);
			return queryRulesBatched;
		});
		totalRules = totalRulesReturnValue;
		return result;
	}

	private void AdjustQueryRuleCollection(SearchObjectFilter queryRuleFilter, QueryRuleCollection queryRuleCollection)
	{
		if (queryRuleCollection == null)
		{
			return;
		}
		queryRuleCollection.IsReadOnly = queryRuleFilter.IncludeLowerLevels;
		queryRuleCollection.Manager = this;
		foreach (QueryRule item in queryRuleCollection)
		{
			item.Manager = this;
			item.ReparentChildren();
		}
	}

	public void RemoveQueryRule(QueryRule queryRule)
	{
		DoWebServiceBackedOperation("RemoveQueryRule", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.RemoveQueryRule(queryRule);
			return 1;
		});
	}

	public void UpdateQueryRuleActiveStatus(QueryRule queryRule)
	{
		DoWebServiceBackedOperation("UpdateQueryRuleActiveStatus", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.UpdateQueryRuleActiveStatus(queryRule);
			return 1;
		});
	}

	public void CommitQueryRule(ref QueryRule queryRule)
	{
		QueryRule queryRuleTmp = queryRule;
		DoWebServiceBackedOperation("CommitQueryRule", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.CommitQueryRule(ref queryRuleTmp);
			return 1;
		});
		queryRule = queryRuleTmp;
	}

	public void CommitQueryRuleGroup(ref QueryRuleGroup queryRuleGroup)
	{
		QueryRuleGroup queryRuleGroupTmp = queryRuleGroup;
		DoWebServiceBackedOperation("CommitQueryRuleGroup", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.CommitQueryRuleGroup(ref queryRuleGroupTmp);
			return 1;
		});
		queryRuleGroup = queryRuleGroupTmp;
	}

	public void RemoveQueryRuleGroup(QueryRuleGroup queryRuleGroup)
	{
		DoWebServiceBackedOperation("RemoveQueryRuleGroup", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.RemoveQueryRuleGroup(queryRuleGroup);
			return 1;
		});
	}

	public QueryRuleGroupCollection GetQueryRuleGroups(SearchObjectFilter queryRuleGroupFilter)
	{
		return DoWebServiceBackedOperation("GetQueryRuleGroups", delegate(ISearchServiceApplication serviceApplication)
		{
			QueryRuleGroupCollection queryRuleGroups = serviceApplication.GetQueryRuleGroups(queryRuleGroupFilter);
			AdjustQueryRuleGroupCollection(queryRuleGroupFilter, queryRuleGroups);
			return queryRuleGroups;
		});
	}

	public QueryRuleGroupCollection GetQueryRuleGroupsBatched(SearchObjectFilter queryRuleGroupFilter, int batchSize, int start, out int totalRuleGroups)
	{
		int totalRuleGroupsReturnValue = 0;
		QueryRuleGroupCollection result = DoWebServiceBackedOperation("GetQueryRuleGroupsBatched", delegate(ISearchServiceApplication serviceApplication)
		{
			QueryRuleGroupCollection queryRuleGroupsBatched = serviceApplication.GetQueryRuleGroupsBatched(queryRuleGroupFilter, batchSize, start, out totalRuleGroupsReturnValue);
			AdjustQueryRuleGroupCollection(queryRuleGroupFilter, queryRuleGroupsBatched);
			return queryRuleGroupsBatched;
		});
		totalRuleGroups = totalRuleGroupsReturnValue;
		return result;
	}

	private void AdjustQueryRuleGroupCollection(SearchObjectFilter queryRuleGroupFilter, QueryRuleGroupCollection queryRuleGroupCollection)
	{
		if (queryRuleGroupCollection == null)
		{
			return;
		}
		queryRuleGroupCollection.IsReadOnly = queryRuleGroupFilter.IncludeLowerLevels;
		queryRuleGroupCollection.Manager = this;
		foreach (QueryRuleGroup item in queryRuleGroupCollection)
		{
			item.Manager = this;
			item.ReparentChildren();
		}
	}

	public Microsoft.Office.Server.Search.Query.Rules.BestBetCollection GetBestBets(SearchObjectFilter bestBetFilter)
	{
		return DoWebServiceBackedOperation("GetBestBets", delegate(ISearchServiceApplication serviceApplication)
		{
			Microsoft.Office.Server.Search.Query.Rules.BestBetCollection bestBets = serviceApplication.GetBestBets(bestBetFilter);
			bestBets.Manager = this;
			foreach (Microsoft.Office.Server.Search.Query.Rules.BestBet item in bestBets)
			{
				item.Manager = this;
			}
			return bestBets;
		});
	}

	public void RemoveBestBet(Microsoft.Office.Server.Search.Query.Rules.BestBet bestBet)
	{
		DoWebServiceBackedOperation("RemoveBestBet", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.RemoveBestBet(bestBet);
			return 1;
		});
	}

	public void CommitBestBet(ref Microsoft.Office.Server.Search.Query.Rules.BestBet bestBet)
	{
		Microsoft.Office.Server.Search.Query.Rules.BestBet bestBetpTmp = bestBet;
		DoWebServiceBackedOperation("CommitBestBet", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.CommitBestBet(ref bestBetpTmp);
			return 1;
		});
		bestBet = bestBetpTmp;
	}

	public UserSegmentCollection GetUserSegments(SearchObjectFilter userSegmentFilter)
	{
		return DoWebServiceBackedOperation("GetUserSegments", delegate(ISearchServiceApplication serviceApplication)
		{
			UserSegmentCollection userSegments = serviceApplication.GetUserSegments(userSegmentFilter);
			userSegments.Manager = this;
			foreach (UserSegment item in userSegments)
			{
				item.Manager = this;
			}
			return userSegments;
		});
	}

	public void RemoveUserSegment(UserSegment userSegment)
	{
		DoWebServiceBackedOperation("RemoveUserSegment", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.RemoveUserSegment(userSegment);
			return 1;
		});
	}

	public void CommitUserSegment(ref UserSegment userSegment)
	{
		UserSegment userSegmentTmp = userSegment;
		DoWebServiceBackedOperation("CommitUserSegment", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.CommitUserSegment(ref userSegmentTmp);
			return 1;
		});
		userSegment = userSegmentTmp;
	}

	public IEnumerable<string> GetExistingResultTableTypes(SearchObjectFilter queryRuleFilter)
	{
		return DoWebServiceBackedOperation("GetExistingResultTableTypes", (ISearchServiceApplication serviceApplication) => serviceApplication.GetExistingResultTableTypes(queryRuleFilter));
	}

	public void ImportQueryConfiguration(SearchObjectOwner owningScope, SearchQueryConfigurationSettings package, Dictionary<string, string> queryTemplateParameters)
	{
		DoWebServiceBackedOperation("ImportQueryConfiguration", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.ImportQueryConfiguration(owningScope, package, queryTemplateParameters);
			return 0;
		});
	}

	public void DeleteQueryConfiguration(SearchObjectOwner owningScope, SearchQueryConfigurationSettings package)
	{
		DoWebServiceBackedOperation("DeleteQueryConfiguration", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DeleteQueryConfiguration(owningScope, package);
			return 0;
		});
	}

	public void ExportQueryConfiguration(SearchObjectOwner owningScope, out SearchQueryConfigurationSettings outPackage)
	{
		SearchQueryConfigurationSettings package = null;
		DoWebServiceBackedOperation("ExportQueryConfiguration", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.ExportQueryConfiguration(owningScope, out package);
			return 0;
		});
		outPackage = package;
	}

	public bool ExportQueryConfigurationChunk(SearchObjectOwner owningScope, out SearchQueryConfigurationSettings outPackage, int chunkNo, int chunkSize)
	{
		SearchQueryConfigurationSettings package = null;
		bool result = DoWebServiceBackedOperation("ExportQueryConfigurationChunk", (ISearchServiceApplication serviceApplication) => serviceApplication.ExportQueryConfigurationChunk(owningScope, out package, chunkNo, chunkSize));
		outPackage = package;
		return result;
	}

	public List<ManagedPropertyInfo> GetManagedProperties()
	{
		return new List<ManagedPropertyInfo>(GetManagedProperties(null, 0, null));
	}

	public List<string> GetContentSourceNames()
	{
		return DoWebServiceBackedOperation("GetContentSourceNames", (ISearchServiceApplication serviceApplication) => serviceApplication.GetContentSourceNames());
	}

	public ManagedPropertyInfoCollection GetManagedProperties(string filterString, int includeMappedCrawledPropertiesNum, SearchObjectOwner owner, bool useFilterOnAliases)
	{
		if (owner != null)
		{
			accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		}
		ManagedPropertyInfoCollection managedPropertyInfoCollection = new ManagedPropertyInfoCollection();
		string lastPropertyName = null;
		ManagedPropertyInfoCollection managedPropertyInfoCollection2;
		do
		{
			managedPropertyInfoCollection2 = DoWebServiceBackedOperation("QueryManagedProperties", (ISearchServiceApplication serviceApplication) => serviceApplication.QueryManagedProperties(filterString, 500, lastPropertyName, forward: true, includeMappedCrawledPropertiesNum, useFilterOnAliases, owner));
			managedPropertyInfoCollection.AddRange(managedPropertyInfoCollection2);
			lastPropertyName = managedPropertyInfoCollection2.LastItemName;
		}
		while (managedPropertyInfoCollection2.Count() == 500);
		managedPropertyInfoCollection.TotalCount = managedPropertyInfoCollection.Count();
		return managedPropertyInfoCollection;
	}

	public ManagedPropertyInfoCollection QueryManagedProperties(string filterString, int count, string lastPropertyName, bool forward, int includeMappedCrawledPropertiesNum, bool useFilterOnAliases, SearchObjectOwner owner)
	{
		if (owner != null)
		{
			accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		}
		return DoWebServiceBackedOperation("QueryManagedProperties", (ISearchServiceApplication serviceApplication) => serviceApplication.QueryManagedProperties(filterString, count, lastPropertyName, forward, includeMappedCrawledPropertiesNum, useFilterOnAliases, owner));
	}

	public ManagedPropertyInfoCollection GetManagedProperties(string filterString, int includeMappedCrawledPropertiesNum, SearchObjectOwner owner)
	{
		return GetManagedProperties(filterString, includeMappedCrawledPropertiesNum, owner, useFilterOnAliases: false);
	}

	public ManagedPropertyInfo CreateManagedProperty(string managedPropertyName, ManagedDataType type, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		return DoWebServiceBackedOperation("CreateManagedProperty", (ISearchServiceApplication serviceApplication) => serviceApplication.CreateManagedProperty(managedPropertyName, type, owner));
	}

	public ManagedPropertyInfo GetManagedProperty(string managedPropertyName, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		return DoWebServiceBackedOperation("GetManagedProperty", (ISearchServiceApplication serviceApplication) => serviceApplication.GetManagedProperty(managedPropertyName, owner));
	}

	public ManagedPropertyInfo SetManagedPropertyMappings(ManagedPropertyInfo managedProperty, IEnumerable<MappingInfo> mappingCollection, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		return DoWebServiceBackedOperation("SetManagedPropertyMappings", (ISearchServiceApplication serviceApplication) => serviceApplication.SetManagedPropertyMappings(managedProperty, mappingCollection, owner));
	}

	public string[] GetManagedPropertyAliases(ManagedPropertyInfo managedProperty, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		return DoWebServiceBackedOperation("GetManagedPropertyAliases", (ISearchServiceApplication serviceApplication) => serviceApplication.GetManagedPropertyAliases(managedProperty, owner));
	}

	public void SetManagedPropertyAliases(ManagedPropertyInfo managedProperty, string[] aliases, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		DoWebServiceBackedOperation("SetManagedPropertyAliases", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.SetManagedPropertyAliases(managedProperty, aliases, owner);
			return 1;
		});
	}

	public List<MappingInfo> GetManagedPropertyMappings(ManagedPropertyInfo managedProperty, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		return DoWebServiceBackedOperation("GetManagedPropertyMappings", (ISearchServiceApplication serviceApplication) => serviceApplication.GetManagedPropertyMappings(managedProperty, owner));
	}

	public void DeleteManagedProperty(ManagedPropertyInfo managedProperty, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		DoWebServiceBackedOperation("DeleteManagedProperty", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DeleteManagedProperty(managedProperty, owner);
			return 1;
		});
	}

	public ManagedPropertyInfo UpdateManagedProperty(ManagedPropertyInfo managedProperty, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		return DoWebServiceBackedOperation("UpdateManagedProperty", (ISearchServiceApplication serviceApplication) => serviceApplication.UpdateManagedProperty(managedProperty, owner));
	}

	public CategoryInfoCollection GetAllCategories(SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		return DoWebServiceBackedOperation("GetAllCategories", (ISearchServiceApplication serviceApplication) => serviceApplication.GetAllCategories(owner));
	}

	public List<CrawledPropertyInfo> QueryCrawledProperties(CategoryInfo category, string findString, int count, Guid lastPropset, string lastPropertyName, bool forward, bool includeManagedMappedProperties, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		return DoWebServiceBackedOperation("QueryCrawledProperties", (ISearchServiceApplication serviceApplication) => serviceApplication.QueryCrawledProperties(category, findString, count, lastPropset, lastPropertyName, forward, includeManagedMappedProperties, owner));
	}

	public void DeleteCategory(CategoryInfo category, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		DoWebServiceBackedOperation("DeleteCategory", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DeleteCategory(category, owner);
			return 1;
		});
	}

	public CategoryInfo UpdateCategory(string categoryName, CategoryInfo category, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		return DoWebServiceBackedOperation("UpdateCategory", (ISearchServiceApplication serviceApplication) => serviceApplication.UpdateCategory(categoryName, category, owner));
	}

	public void DeleteUnmappedProperties(CategoryInfo category, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		DoWebServiceBackedOperation("DeleteUnmappedProperties", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DeleteUnmappedProperties(category, owner);
			return 1;
		});
	}

	public List<CrawledPropertyInfo> GetAllCrawledProperties(string filterString, string categoryName, int numManagedPropertyMapping, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		return DoWebServiceBackedOperation("GetAllCrawledProperties", (ISearchServiceApplication serviceApplication) => serviceApplication.GetAllCrawledProperties(filterString, categoryName, numManagedPropertyMapping, owner));
	}

	public CrawledPropertyInfo UpdateCrawledProperty(CrawledPropertyInfo crawledProperty, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		return DoWebServiceBackedOperation("UpdateCrawledProperty", (ISearchServiceApplication serviceApplication) => serviceApplication.UpdateCrawledProperty(crawledProperty, owner));
	}

	public List<CrawledPropertyInfo> GetMappedCrawledProperties(ManagedPropertyInfo managedProperty, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		return DoWebServiceBackedOperation("GetMappedCrawledProperties", (ISearchServiceApplication serviceApplication) => serviceApplication.GetMappedCrawledProperties(managedProperty, owner));
	}

	public CrawledPropertyInfo GetCrawledProperty(Guid propertySet, string name, int includeNumSamples, bool includeManagedMappedProperties, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		return DoWebServiceBackedOperation("GetCrawledProperty", (ISearchServiceApplication serviceApplication) => serviceApplication.GetCrawledProperty(propertySet, name, includeNumSamples, includeManagedMappedProperties, owner));
	}

	public CrawledPropertyInfo PromoteImplicitCrawledProperty(CrawledPropertyInfo implicitCrawledProperty, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		return DoWebServiceBackedOperation("PromoteImplicitCrawledProperty", (ISearchServiceApplication ssa) => ssa.PromoteImplicitCrawledProperty(implicitCrawledProperty, owner));
	}

	public ManagedPropertyInfoCollection GetMappedManagedProperties(CrawledPropertyInfo crawledProperty, SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		return DoWebServiceBackedOperation("GetMappedManagedProperties", (ISearchServiceApplication serviceApplication) => serviceApplication.GetMappedManagedProperties(crawledProperty, owner));
	}

	public SearchSchemaConfigurationSettings ExportSchema(SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		return DoWebServiceBackedOperation("Export", (ISearchServiceApplication serviceApplication) => serviceApplication.ExportSchema(owner));
	}

	public IEnumerable<string> ImportSchema(SearchObjectOwner owner, SearchSchemaConfigurationSettings importSchema)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		return DoWebServiceBackedOperation("Import", asService: false, 1800000, 1800000, (ISearchServiceApplication serviceApplication) => serviceApplication.ImportSchema(owner, importSchema));
	}

	public IEnumerable<string> ImportSchemaWithRestrictions(SearchObjectOwner owner, SearchSchemaConfigurationSettings importSchema)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		return DoWebServiceBackedOperation("Import", asService: false, 1800000, 1800000, (ISearchServiceApplication serviceApplication) => serviceApplication.ImportSchemaWithRestrictions(owner, importSchema));
	}

	public AliasInfoCollection GetAllAliases(SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		return DoWebServiceBackedOperation("GetAllAliases", (ISearchServiceApplication serviceApplication) => serviceApplication.GetAllAliases(owner));
	}

	public IEnumerable<string> GetAllFullTextIndexes(SearchObjectOwner owner)
	{
		accessChecker.CheckChildFarmRights(owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		return DoWebServiceBackedOperation("GetAllFullTextIndexes", (ISearchServiceApplication ssa) => ssa.GetAllFullTextIndexes(owner));
	}

	public int GetPropertyQueryRuleCount(string propertyName, string propertyValue)
	{
		return DoWebServiceBackedOperation("GetPropertyQueryRuleCount", (ISearchServiceApplication serviceApplication) => serviceApplication.GetPropertyQueryRuleCount(propertyName, propertyValue));
	}

	public int GetUrlRuleCount(string matchString)
	{
		return DoWebServiceBackedOperation("GetUrlRuleCount", (ISearchServiceApplication serviceApplication) => serviceApplication.GetUrlRuleCount(matchString));
	}

	public int GetScopeRowCount(string scopeName, Guid consumerId)
	{
		return DoWebServiceBackedOperation("GetScopeRowCount", (ISearchServiceApplication serviceApplication) => serviceApplication.GetScopeRowCount(scopeName, consumerId));
	}

	public List<string> GetConsumers()
	{
		return DoWebServiceBackedOperation("GetConsumers", (ISearchServiceApplication serviceApplication) => serviceApplication.GetConsumers());
	}

	public string GetSearchApplicationDisplayName()
	{
		return DoWebServiceBackedOperation("GetSearchApplicationDisplayName", (ISearchServiceApplication serviceApplication) => serviceApplication.GetSearchApplicationDisplayName());
	}

	public string GetSearchAlertNotificationFormat()
	{
		return DoWebServiceBackedOperation("GetSearchAlertNotificationFormat", (ISearchServiceApplication serviceApplication) => serviceApplication.GetSearchAlertNotificationFormat());
	}

	public AlertManagerInfo GetSearchAlertManagerInfo()
	{
		return DoWebServiceBackedOperation("GetSearchAlertManagerInfo", (ISearchServiceApplication serviceApplication) => serviceApplication.GetSearchAlertManagerInfo());
	}

	public int AddConsumer(string consumerName)
	{
		return DoWebServiceBackedOperation("AddConsumer", (ISearchServiceApplication serviceApplication) => serviceApplication.AddConsumer(consumerName));
	}

	public void DeleteConsumer(string consumerName)
	{
		DoWebServiceBackedOperation("DeleteConsumer", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DeleteConsumer(consumerName);
			return 1;
		});
	}

	public ScopesManagerInfo GetScopesManagerInfo()
	{
		return DoWebServiceBackedOperation("GetScopesManagerInfo", (ISearchServiceApplication serviceApplication) => serviceApplication.GetScopesManagerInfo());
	}

	public VolatileScopesManagerInfo GetVolatileScopesManagerInfo()
	{
		return DoWebServiceBackedOperation("GetVolatileScopesManagerInfo", (ISearchServiceApplication serviceApplication) => serviceApplication.GetVolatileScopesManagerInfo());
	}

	public void SetScopesManagerInfo(ScopesManagerInfo scopesManagerInfo)
	{
		DoWebServiceBackedOperation("SetScopesManagerInfo", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.SetScopesManagerInfo(scopesManagerInfo);
			return 1;
		});
	}

	public void StartScopesCompilation()
	{
		DoWebServiceBackedOperation("StartScopesCompilation", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.StartScopesCompilation();
			return 1;
		});
	}

	public int GetScopesCount()
	{
		return DoWebServiceBackedOperation("GetScopesCount", (ISearchServiceApplication serviceApplication) => serviceApplication.GetScopesCount());
	}

	public int GetVisibleScopesCount()
	{
		return DoWebServiceBackedOperation("GetVisibleScopesCount", (ISearchServiceApplication serviceApplication) => serviceApplication.GetVisibleScopesCount());
	}

	public List<ScopeInfo> GetScopesInfo()
	{
		return DoWebServiceBackedOperation("GetScopesInfo", (ISearchServiceApplication serviceApplication) => serviceApplication.GetScopesInfo());
	}

	public List<ScopeInfo> GetScopesForConsumer(string consumerName)
	{
		return DoWebServiceBackedOperation("GetScopesForConsumer", (ISearchServiceApplication serviceApplication) => serviceApplication.GetScopesForConsumer(consumerName));
	}

	public List<ScopeInfo> GetUnusedScopesForConsumer(string consumerName)
	{
		return DoWebServiceBackedOperation("GetUnusedScopesForConsumer", (ISearchServiceApplication serviceApplication) => serviceApplication.GetUnusedScopesForConsumer(consumerName));
	}

	public int GetScopeIDFromName(string consumerName, string name)
	{
		return DoWebServiceBackedOperation("GetScopeIDFromName", (ISearchServiceApplication serviceApplication) => serviceApplication.GetScopeIDFromName(consumerName, name));
	}

	public int GetDisplayGroupsCount()
	{
		return DoWebServiceBackedOperation("GetDisplayGroupsCount", (ISearchServiceApplication serviceApplication) => serviceApplication.GetDisplayGroupsCount());
	}

	public List<DisplayGroupInfo> GetDisplayGroupsInfo()
	{
		return DoWebServiceBackedOperation("GetDisplayGroupsInfo", (ISearchServiceApplication serviceApplication) => serviceApplication.GetDisplayGroupsInfo());
	}

	public List<DisplayGroupInfo> GetDisplayGroupsForConsumer(string consumerName)
	{
		return DoWebServiceBackedOperation("GetDisplayGroupsForConsumer", (ISearchServiceApplication serviceApplication) => serviceApplication.GetDisplayGroupsForConsumer(consumerName));
	}

	public int GetDisplayGroupIDFromName(string consumerName, string name)
	{
		return DoWebServiceBackedOperation("GetDisplayGroupIDFromName", (ISearchServiceApplication serviceApplication) => serviceApplication.GetDisplayGroupIDFromName(consumerName, name));
	}

	public int AddScope(ScopeInfo scopeInfo, out int statusCode)
	{
		int l_statusCode = 0;
		int result = DoWebServiceBackedOperation("AddScope", (ISearchServiceApplication serviceApplication) => serviceApplication.AddScope(scopeInfo, out l_statusCode));
		statusCode = l_statusCode;
		return result;
	}

	public void DropScope(int scopeId)
	{
		DoWebServiceBackedOperation("DropScope", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DropScope(scopeId);
			return 1;
		});
	}

	public List<int> GetContainingDisplayGroups(int scopeId)
	{
		return DoWebServiceBackedOperation("GetContainingDisplayGroups", (ISearchServiceApplication serviceApplication) => serviceApplication.GetContainingDisplayGroups(scopeId));
	}

	public ScopeInfo GetScopeInfo(int scopeId)
	{
		return DoWebServiceBackedOperation("GetScopeInfo", (ISearchServiceApplication serviceApplication) => serviceApplication.GetScopeInfo(scopeId));
	}

	public ScopeInfo GetVolatileScopeInfo(int scopeId)
	{
		return DoWebServiceBackedOperation("GetVolatileScopeInfo", (ISearchServiceApplication serviceApplication) => serviceApplication.GetVolatileScopeInfo(scopeId));
	}

	public void SetScopeInfo(ScopeInfo scopeInfo)
	{
		DoWebServiceBackedOperation("SetScopeInfo", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.SetScopeInfo(scopeInfo);
			return 1;
		});
	}

	public int GetRulesCount(int scopeId, out int statusCode)
	{
		int l_statusCode = 0;
		int result = DoWebServiceBackedOperation("GetRulesCount", (ISearchServiceApplication serviceApplication) => serviceApplication.GetRulesCount(scopeId, out l_statusCode));
		statusCode = l_statusCode;
		return result;
	}

	public List<RuleInfo> GetRulesInfo(int scopeId, out int statusCode)
	{
		int l_statusCode = 0;
		List<RuleInfo> result = DoWebServiceBackedOperation("GetRulesInfo", (ISearchServiceApplication serviceApplication) => serviceApplication.GetRulesInfo(scopeId, out l_statusCode));
		statusCode = l_statusCode;
		return result;
	}

	public int AddRule(RuleInfo ruleInfo, int scopeId)
	{
		return DoWebServiceBackedOperation("AddRule", (ISearchServiceApplication serviceApplication) => serviceApplication.AddRule(ruleInfo, scopeId));
	}

	public void DropRule(int ruleId)
	{
		DoWebServiceBackedOperation("DropRule", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DropRule(ruleId);
			return 1;
		});
	}

	public RuleInfo GetRuleInfo(int ruleId)
	{
		return DoWebServiceBackedOperation("GetRuleInfo", (ISearchServiceApplication serviceApplication) => serviceApplication.GetRuleInfo(ruleId));
	}

	public void SetRuleInfo(RuleInfo ruleInfo)
	{
		DoWebServiceBackedOperation("SetRuleInfo", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.SetRuleInfo(ruleInfo);
			return 1;
		});
	}

	public int AddDisplayGroup(DisplayGroupInfo displayGroupInfo, out int statusCode)
	{
		int l_statusCode = 0;
		int result = DoWebServiceBackedOperation("AddDisplayGroup", (ISearchServiceApplication serviceApplication) => serviceApplication.AddDisplayGroup(displayGroupInfo, out l_statusCode));
		statusCode = l_statusCode;
		return result;
	}

	public void DropDisplayGroup(int displayGroupId)
	{
		DoWebServiceBackedOperation("DropDisplayGroup", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DropDisplayGroup(displayGroupId);
			return 1;
		});
	}

	public DisplayGroupInfo GetDisplayGroupInfo(int displayGroupId)
	{
		return DoWebServiceBackedOperation("GetDisplayGroupInfo", (ISearchServiceApplication serviceApplication) => serviceApplication.GetDisplayGroupInfo(displayGroupId));
	}

	public void SetDisplayGroupInfo(DisplayGroupInfo displayGroupInfo)
	{
		DoWebServiceBackedOperation("SetDisplayGroupInfo", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.SetDisplayGroupInfo(displayGroupInfo);
			return 1;
		});
	}

	public List<int> GetDisplayGroupListInfo(int displayGroupId)
	{
		return DoWebServiceBackedOperation("GetDisplayGroupListInfo", (ISearchServiceApplication serviceApplication) => serviceApplication.GetDisplayGroupListInfo(displayGroupId));
	}

	public void SetDisplayGroupListInfo(int displayGroupId, List<int> scopeIds)
	{
		DoWebServiceBackedOperation("SetDisplayGroupListInfo", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.SetDisplayGroupListInfo(displayGroupId, scopeIds);
			return 1;
		});
	}

	public List<string> GetChangedConsumers(ref long lastChangeTimeStamp)
	{
		long l_lastChangeTimeStamp = lastChangeTimeStamp;
		List<string> result = DoWebServiceBackedOperation("GetChangedConsumers", (ISearchServiceApplication serviceApplication) => serviceApplication.GetChangedConsumers(ref l_lastChangeTimeStamp));
		lastChangeTimeStamp = l_lastChangeTimeStamp;
		return result;
	}

	public ConsumerInfo GetConsumerInformation(string consumerName)
	{
		return DoWebServiceBackedOperation("GetConsumerInformation", (ISearchServiceApplication serviceApplication) => serviceApplication.GetConsumerInformation(consumerName));
	}

	public string GetSearchApplicationName()
	{
		return DoWebServiceBackedOperation("GetSearchApplicationName", (ISearchServiceApplication serviceApplication) => serviceApplication.GetSearchApplicationName());
	}

	public Keyword GetSpecialTerm(string term, string consumerGroupId)
	{
		string operationName = "GetSpecialTerm";
		return DoWebServiceBackedOperation(operationName, delegate(ISearchServiceApplication serviceApplication)
		{
			Keyword keyword = null;
			try
			{
				return serviceApplication.GetSpecialTerm(term, consumerGroupId);
			}
			catch (FaultException<SearchServiceApplicationFault> ex)
			{
				ULS.SendTraceTag(1684748648u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--Error occured: {1}", operationName, ex.ToString());
				if (ex.Detail.FaultType == SearchServiceApplicationFaultType.SpecialTerm_NotFound)
				{
					throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SpecialTerm_NotFound));
				}
				throw;
			}
		});
	}

	public void AddSpecialTerm(ref Keyword term, string consumerGroupId)
	{
		Keyword termClone = term.Clone();
		DoWebServiceBackedOperation("AddSpecialTerm", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.AddSpecialTerm(ref termClone, consumerGroupId);
			return 1;
		});
		term.id = termClone.id;
	}

	public Dictionary<string, Keyword> GetSpecialTermsInfo(KeywordView view, KeywordFilter filter, string value, string consumerGpId)
	{
		return DoWebServiceBackedOperation("GetSpecialTermsInfo", (ISearchServiceApplication serviceApplication) => serviceApplication.GetSpecialTermsInfo(view, filter, value, consumerGpId));
	}

	public int GetSpecialTermsCount(KeywordView view, KeywordFilter filter, string value, string consumerGpId)
	{
		return DoWebServiceBackedOperation("GetSpecialTermsCount", (ISearchServiceApplication serviceApplication) => serviceApplication.GetSpecialTermsCount(view, filter, value, consumerGpId));
	}

	public void DropSpecialTerm(Keyword term)
	{
		DoWebServiceBackedOperation("DropSpecialTerm", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DropSpecialTerm(term);
			return 1;
		});
	}

	public void SetSpecialTermInfo(Keyword term, string consumerGpId)
	{
		string operationName = "SetSpecialTermInfo";
		DoWebServiceBackedOperation(operationName, delegate(ISearchServiceApplication serviceApplication)
		{
			try
			{
				serviceApplication.SetSpecialTermInfo(term, consumerGpId);
			}
			catch (FaultException<SearchServiceApplicationFault> ex)
			{
				ULS.SendTraceTag(1684748653u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--Error occured: {1}", operationName, ex.ToString());
				if (ex.Detail.FaultType == SearchServiceApplicationFaultType.SpecialTerm_DuplicateError)
				{
					throw new ArgumentException(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SpecialTerm_DuplicateError), term.Term));
				}
				throw;
			}
			return 1;
		});
	}

	public Dictionary<string, Keyword> GetSpecialTermsInfoForBestBet(BestBet parentBestBet)
	{
		return DoWebServiceBackedOperation("GetSpecialTermsInfoForBestBet", (ISearchServiceApplication serviceApplication) => serviceApplication.GetSpecialTermsInfoForBestBet(parentBestBet));
	}

	public int GetSpecialTermsCountForBestBet(BestBet parentBestBet)
	{
		return DoWebServiceBackedOperation("GetSpecialTermsCountForBestBet", (ISearchServiceApplication serviceApplication) => serviceApplication.GetSpecialTermsCountForBestBet(parentBestBet));
	}

	public BestBet GetBestBet(Uri url, string consumerGpId)
	{
		string operationName = "GetBestBet";
		return DoWebServiceBackedOperation(operationName, delegate(ISearchServiceApplication serviceApplication)
		{
			BestBet bestBet = null;
			try
			{
				return serviceApplication.GetBestBet(url, consumerGpId);
			}
			catch (FaultException<SearchServiceApplicationFault> ex)
			{
				ULS.SendTraceTag(1684748654u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--Error occured: {1}", operationName, ex.ToString());
				if (ex.Detail.FaultType == SearchServiceApplicationFaultType.BestBet_NotFound)
				{
					throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BestBet_NotFound));
				}
				throw;
			}
		});
	}

	public BestBet GetBestBetForSpecialTerm(Uri url, Keyword parentSpecialTerm, string consumerGpId)
	{
		string operationName = "GetBestBetForSpecialTerm";
		BestBet bestBet = DoWebServiceBackedOperation(operationName, delegate(ISearchServiceApplication serviceApplication)
		{
			BestBet bestBet2 = null;
			try
			{
				return serviceApplication.GetBestBetForSpecialTerm(url, parentSpecialTerm, consumerGpId);
			}
			catch (FaultException<SearchServiceApplicationFault> ex)
			{
				ULS.SendTraceTag(1684748655u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--Error occured: {1}", operationName, ex.ToString());
				if (ex.Detail.FaultType == SearchServiceApplicationFaultType.BestBet_NotFound)
				{
					throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BestBet_NotFound));
				}
				throw;
			}
		});
		if (bestBet != null)
		{
			if (parentSpecialTerm.parent != null || bestBet.Parent == null)
			{
				bestBet.Parent = parentSpecialTerm.parent;
			}
			if (bestBet.parentSpecialTerms == null)
			{
				bestBet.parentSpecialTerms = new KeywordCollection(bestBet);
			}
		}
		return bestBet;
	}

	public void AddNewBestBet(ref BestBet bestBet, Keyword specialTerm, int order, string consumerGpId)
	{
		string operationName = "AddNewBestBet";
		BestBet localBest = bestBet;
		DoWebServiceBackedOperation(operationName, delegate(ISearchServiceApplication serviceApplication)
		{
			try
			{
				serviceApplication.AddNewBestBet(ref localBest, specialTerm, order, consumerGpId);
			}
			catch (FaultException<SearchServiceApplicationFault> ex)
			{
				ULS.SendTraceTag(1714828653u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--Error occured: {1}", operationName, ex.ToString());
				if (ex.Detail.FaultType == SearchServiceApplicationFaultType.BestBet_OrderDuplicationError)
				{
					throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BestBet_OrderDuplicationError));
				}
				throw;
			}
			return 1;
		});
		bestBet = localBest;
	}

	public void AddBestBetLink(BestBet bestBet, Keyword parentSpecialTerm, int order)
	{
		string operationName = "AddBestBetLink";
		DoWebServiceBackedOperation(operationName, delegate(ISearchServiceApplication serviceApplication)
		{
			try
			{
				serviceApplication.AddBestBetLink(bestBet, parentSpecialTerm, order);
			}
			catch (FaultException<SearchServiceApplicationFault> ex)
			{
				ULS.SendTraceTag(1684748657u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--Error occured: {1}", operationName, ex.ToString());
				if (ex.Detail.FaultType == SearchServiceApplicationFaultType.BestBet_OrderDuplicationError)
				{
					throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BestBet_OrderDuplicationError));
				}
				throw;
			}
			return 1;
		});
	}

	public void RemoveBestBetLink(Keyword parentSpecialTerm, BestBet bestBet)
	{
		DoWebServiceBackedOperation("RemoveBestBetLink", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.RemoveBestBetLink(parentSpecialTerm, bestBet);
			return 1;
		});
	}

	public Dictionary<Uri, BestBet> GetBestBetsInfoForSpecialTerm(Keyword st, ref ArrayList bestBetIds)
	{
		ArrayList l_bestBetIds = bestBetIds;
		string operationName = "GetBestBetsInfoForSpecialTerm";
		Dictionary<Uri, BestBet> result = DoWebServiceBackedOperation(operationName, (ISearchServiceApplication serviceApplication) => serviceApplication.GetBestBetsInfoForSpecialTerm(st, ref l_bestBetIds));
		bestBetIds = l_bestBetIds;
		return result;
	}

	public int GetBestBetsCountForSpecialTerm(Keyword st)
	{
		return DoWebServiceBackedOperation("GetBestBetsCountForSpecialTerm", (ISearchServiceApplication serviceApplication) => serviceApplication.GetBestBetsCountForSpecialTerm(st));
	}

	public ArrayList GetBestBetsOrderInfoForSpecialTerm(Keyword st)
	{
		return DoWebServiceBackedOperation("GetBestBetsOrderInfoForSpecialTerm", (ISearchServiceApplication serviceApplication) => serviceApplication.GetBestBetsOrderInfoForSpecialTerm(st));
	}

	public Dictionary<Uri, BestBet> GetBestBetsInfo(BestBetFilter filter, string value, string consumerGpId)
	{
		return DoWebServiceBackedOperation("GetBestBetsInfo", (ISearchServiceApplication serviceApplication) => serviceApplication.GetBestBetsInfo(filter, value, consumerGpId));
	}

	public int GetBestBetsCount(BestBetFilter filter, string value, string consumerGpId)
	{
		return DoWebServiceBackedOperation("GetBestBetsCount", (ISearchServiceApplication serviceApplication) => serviceApplication.GetBestBetsCount(filter, value, consumerGpId));
	}

	public void SetBestBetInfo(BestBet bestBet, string consumerGpId)
	{
		DoWebServiceBackedOperation("SetBestBetInfo", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.SetBestBetInfo(bestBet, consumerGpId);
			return 1;
		});
	}

	public void UpdateBestBetsOrder(Keyword parentSpecialTerm, ArrayList bestBetIds)
	{
		DoWebServiceBackedOperation("UpdateBestBetsOrder", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.UpdateBestBetsOrder(parentSpecialTerm, bestBetIds);
			return 1;
		});
	}

	public Synonym GetSynonym(string term, Keyword parentSpecialTerm)
	{
		string operationName = "GetSynonym";
		return DoWebServiceBackedOperation(operationName, delegate(ISearchServiceApplication serviceApplication)
		{
			Synonym synonym = null;
			try
			{
				return serviceApplication.GetSynonym(term, parentSpecialTerm);
			}
			catch (FaultException<SearchServiceApplicationFault> ex)
			{
				ULS.SendTraceTag(1684748661u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--Error occured: {1}", operationName, ex.ToString());
				if (ex.Detail.FaultType == SearchServiceApplicationFaultType.Synonym_NotFound)
				{
					throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Synonym_NotFound));
				}
				throw;
			}
		});
	}

	public int GetSynonymsCountForSpecialTerm(Keyword parentSpecialTerm)
	{
		return DoWebServiceBackedOperation("GetSynonymsCountForSpecialTerm", (ISearchServiceApplication serviceApplication) => serviceApplication.GetSynonymsCountForSpecialTerm(parentSpecialTerm));
	}

	public void AddSynonym(Synonym syn, Keyword parentSpecialTerm)
	{
		string operationName = "AddSynonym";
		DoWebServiceBackedOperation(operationName, delegate(ISearchServiceApplication serviceApplication)
		{
			try
			{
				serviceApplication.AddSynonym(syn, parentSpecialTerm);
			}
			catch (FaultException<SearchServiceApplicationFault> ex)
			{
				ULS.SendTraceTag(1701590114u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "SearchServiceApplicationProxy::{0}--Error occured: {1}", operationName, ex.ToString());
				if (ex.Detail.FaultType == SearchServiceApplicationFaultType.SpecialTerm_DuplicateError)
				{
					throw new ArgumentException(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SpecialTerm_DuplicateError), syn.Term));
				}
				throw;
			}
			return 1;
		});
	}

	public void DropSynonym(Synonym syn, Keyword parentSpecialTerm)
	{
		DoWebServiceBackedOperation("DropSynonym", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DropSynonym(syn, parentSpecialTerm);
			return 1;
		});
	}

	public Dictionary<string, Synonym> GetSynonymsInfoSpecialTerm(Keyword parentSpecialTerm)
	{
		return DoWebServiceBackedOperation("GetSynonymsInfoSpecialTerm", (ISearchServiceApplication serviceApplication) => serviceApplication.GetSynonymsInfoSpecialTerm(parentSpecialTerm));
	}

	public void AddResultSource(SourceRecord source)
	{
		DoWebServiceBackedOperation("AddResultSource", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.AddResultSource(source);
			return 1;
		});
	}

	public void DeleteResultSource(string sourceName, SearchObjectOwner owner)
	{
		DoWebServiceBackedOperation("DeleteResultSource", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DeleteResultSource(sourceName, owner);
			return 1;
		});
	}

	public SourceRecord UpdateResultSource(SourceRecord source)
	{
		return DoWebServiceBackedOperation("UpdateResultSource", (ISearchServiceApplication serviceApplication) => serviceApplication.UpdateResultSource(source));
	}

	public DateTime? UpdateResultSourceActiveValue(Guid sourceId, SearchObjectOwner owner, bool active)
	{
		return DoWebServiceBackedOperation("UpdateResultSourceActiveValue", (ISearchServiceApplication serviceApplication) => serviceApplication.UpdateResultSourceActiveValue(sourceId, owner, active));
	}

	public SourceRecord GetResultSourceById(Guid sourceId, SearchObjectOwner owner)
	{
		return DoWebServiceBackedOperation("GetResultSourceById", (ISearchServiceApplication serviceApplication) => serviceApplication.GetResultSourceById(sourceId, owner));
	}

	public SourceRecord GetResultSourceByName(string name, SearchObjectOwner owner)
	{
		return DoWebServiceBackedOperation("GetResultSourceByName", (ISearchServiceApplication serviceApplication) => serviceApplication.GetResultSourceByName(name, owner));
	}

	public List<SourceRecord> GetResultSourceList(SearchObjectFilter filter, bool includeInactive)
	{
		return DoWebServiceBackedOperation("GetResultSourceList", (ISearchServiceApplication serviceApplication) => serviceApplication.GetResultSourceList(filter, includeInactive));
	}

	public List<SourceRecord> GetResultSourceListWithDefault(SearchObjectFilter filter, bool includeInactive, out SourceRecord defaultSource)
	{
		SourceRecord defaultSourceTemp = null;
		List<SourceRecord> result = DoWebServiceBackedOperation("GetResultSourceListWithDefault", (ISearchServiceApplication serviceApplication) => serviceApplication.GetResultSourceListWithDefault(filter, includeInactive, out defaultSourceTemp));
		defaultSource = defaultSourceTemp;
		return result;
	}

	public SourceRecord GetDefaultResultSource(SearchObjectOwner owner)
	{
		return DoWebServiceBackedOperation("GetDefaultResultSource", (ISearchServiceApplication serviceApplication) => serviceApplication.GetDefaultResultSource(owner));
	}

	public SourceRecord UpdateDefaultResultSource(Guid sourceId, SearchObjectOwner owner)
	{
		return DoWebServiceBackedOperation("UpdateDefaultResultSource", (ISearchServiceApplication serviceApplication) => serviceApplication.UpdateDefaultResultSource(sourceId, owner));
	}

	public List<Microsoft.Office.Server.Search.Administration.Query.SearchProvider> GetSearchProviderList()
	{
		return DoWebServiceBackedOperation("GetSearchProviderList", (ISearchServiceApplication serviceApplication) => serviceApplication.GetSearchProviderList());
	}

	public IDictionary<Guid, string> GetResultSourceNamesByIds(IEnumerable<Guid> sourceIds)
	{
		return DoWebServiceBackedOperation("GetResultSourceNamesByIds", (ISearchServiceApplication serviceApplication) => serviceApplication.GetResultSourceNamesByIds(sourceIds));
	}

	public long GetLastLocationConfigurationUpdate(long oldUpdateStamp)
	{
		return DoWebServiceBackedOperation("GetLastLocationConfigurationUpdate", (ISearchServiceApplication serviceApplication) => serviceApplication.GetLastLocationConfigurationUpdate(oldUpdateStamp));
	}

	public string GetLocationDescription(int id)
	{
		return DoWebServiceBackedOperation("GetLocationDescription", (ISearchServiceApplication serviceApplication) => serviceApplication.GetLocationDescription(id));
	}

	public void AddNewLocationConfiguration(LocationConfiguration configuration)
	{
		DoWebServiceBackedOperation("AddNewLocationConfiguration", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.AddNewLocationConfiguration(configuration);
			return 1;
		});
	}

	public void UpdateLocationConfiguration(LocationConfiguration configuration)
	{
		DoWebServiceBackedOperation("UpdateLocationConfiguration", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.UpdateLocationConfiguration(configuration);
			return 1;
		});
	}

	public void PutLocationVisualization(int id, Visualization visualization, bool shouldFirstDeleteAllVisualisations)
	{
		DoWebServiceBackedOperation("PutLocationVisualization", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.PutLocationVisualization(id, visualization, shouldFirstDeleteAllVisualisations);
			return 1;
		});
	}

	public bool DeleteLocationConfiguration(int id)
	{
		return DoWebServiceBackedOperation("DeleteLocationConfiguration", (ISearchServiceApplication serviceApplication) => serviceApplication.DeleteLocationConfiguration(id));
	}

	public Dictionary<string, Visualization> GetSharepointLocationVisualizations(int id)
	{
		return DoWebServiceBackedOperation("GetSharepointLocationVisualizations", (ISearchServiceApplication serviceApplication) => serviceApplication.GetSharepointLocationVisualizations(id));
	}

	public Dictionary<string, Visualization> GetLocationVisualizations(int id)
	{
		return DoWebServiceBackedOperation("GetLocationVisualizations", (ISearchServiceApplication serviceApplication) => serviceApplication.GetLocationVisualizations(id));
	}

	public LocationConfiguration[] GetLocationConfigurations(out long lastUpdate, out bool useCrawlProxy)
	{
		bool l_useCrawlProxy = false;
		long l_lastUpdate = 0L;
		string operationName = "GetLocationConfigurations";
		LocationConfiguration[] array = DoWebServiceBackedOperation(operationName, (ISearchServiceApplication serviceApplication) => serviceApplication.GetLocationConfigurations(out l_lastUpdate, out l_useCrawlProxy));
		if (array != null)
		{
			for (int num = 0; num < array.Length; num++)
			{
				array[num].SearchAdmin = this;
			}
		}
		lastUpdate = l_lastUpdate;
		useCrawlProxy = l_useCrawlProxy;
		return array;
	}

	public SearchProxyInfo GetProxyInfo()
	{
		return DoWebServiceBackedOperation("GetProxyInfo", (ISearchServiceApplication serviceApplication) => serviceApplication.GetProxyInfo());
	}

	public ResultItemType AddResultItemType(ResultItemType type)
	{
		return AddResultItemType(type, wrapExceptionsForProxy: true);
	}

	public ResultItemType AddResultItemType(ResultItemType type, bool wrapExceptionsForProxy)
	{
		return DoWebServiceBackedOperation("AddResultItemType", (ISearchServiceApplication serviceApplication) => serviceApplication.AddResultItemType(type, wrapExceptionsForProxy));
	}

	public ResultItemType UpdateResultItemType(ResultItemType type)
	{
		return UpdateResultItemType(type, wrapExceptionsForProxy: true);
	}

	public ResultItemType UpdateResultItemType(ResultItemType type, bool wrapExceptionsForProxy)
	{
		return DoWebServiceBackedOperation("UpdateResultItemType", (ISearchServiceApplication serviceApplication) => serviceApplication.UpdateResultItemType(type, wrapExceptionsForProxy));
	}

	public void DeleteResultItemType(ResultItemType type)
	{
		DeleteResultItemType(type, wrapExceptionsForProxy: true);
	}

	public void DeleteResultItemType(ResultItemType type, bool wrapExceptionsForProxy)
	{
		DoWebServiceBackedOperation("DeleteResultItemType", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DeleteResultItemType(type, wrapExceptionsForProxy);
			return 1;
		});
	}

	public ICollection<ResultItemType> GetResultItemTypes(int? id, Guid? internalID, SearchObjectOwner owner, bool includeHigherLevel)
	{
		return GetResultItemTypes(id, internalID, owner, includeHigherLevel, wrapExceptionsForProxy: true);
	}

	public ICollection<ResultItemType> GetResultItemTypes(int? id, Guid? internalID, SearchObjectOwner owner, bool includeHigherLevel, bool wrapExceptionsForProxy)
	{
		return DoWebServiceBackedOperation("GetResultItemTypes", (ISearchServiceApplication serviceApplication) => serviceApplication.GetResultItemTypes(id, internalID, owner, includeHigherLevel, wrapExceptionsForProxy));
	}

	public UserPreferenceSerializeHelper GetUserPreferenceSerializeHelper(byte[] userID)
	{
		return DoWebServiceBackedOperation("GetUserPreferenceSerializeHelper", (ISearchServiceApplication serviceApplication) => serviceApplication.GetUserPreferenceSerializeHelper(userID));
	}

	public int SetUserPreferenceSerializeHelper(byte[] userID, UserPreferenceSerializeHelper preference)
	{
		return DoWebServiceBackedOperation("SetUserPreferenceSerializeHelper", (ISearchServiceApplication serviceApplication) => serviceApplication.SetUserPreferenceSerializeHelper(userID, preference));
	}

	public UserPreferenceSerializeHelper GetUserPreferenceSerializeHelperForTenant(Guid tenantId, byte[] userID)
	{
		return DoWebServiceBackedOperation("GetUserPreferenceSerializeHelperForTenant", (ISearchServiceApplication serviceApplication) => serviceApplication.GetUserPreferenceSerializeHelperForTenant(tenantId, userID));
	}

	public int SetUserPreferenceSerializeHelperSuggestionSettings(Guid tenantId, byte[] userID, string strUserName, bool fEnableQuerySuggestions, bool fEnablePersonalSuggestions, UserPreferenceSerializeHelper preference)
	{
		return DoWebServiceBackedOperation("SetUserPreferenceSerializeHelperSuggestionSettings", (ISearchServiceApplication serviceApplication) => serviceApplication.SetUserPreferenceSerializeHelperSuggestionSettings(tenantId, userID, strUserName, fEnableQuerySuggestions, fEnablePersonalSuggestions, preference));
	}

	public int ClearUserClickHistory(Guid tenantId, byte[] userID, string strUserName, UserPreferenceSerializeHelper preference)
	{
		return DoWebServiceBackedOperation("ClearUserClickHistory", (ISearchServiceApplication serviceApplication) => serviceApplication.ClearUserClickHistory(tenantId, userID, strUserName, preference));
	}

	public int GetSiteCollectionUpgradeStatus(Guid tenantId, Guid spSiteId, out SiteSettingsUpgradeStatus status)
	{
		SiteSettingsUpgradeStatus l_status = SiteSettingsUpgradeStatus.NotUpgraded;
		int result = DoWebServiceBackedOperation("GetSiteCollectionUpgradeStatus", (ISearchServiceApplication serviceApplication) => serviceApplication.GetSiteCollectionUpgradeStatus(tenantId, spSiteId, out l_status));
		status = l_status;
		return result;
	}

	public int SetSiteCollectionUpgradeStatus(Guid tenantId, Guid spSiteId, SiteSettingsUpgradeStatus status, int statusChangeSequence, out SiteSettingsUpgradeStatus originalStatus, out int newStatusChangeSequence)
	{
		SiteSettingsUpgradeStatus l_originalStatus = SiteSettingsUpgradeStatus.NotUpgraded;
		int l_newStatusChangeSequence = 0;
		int result = DoWebServiceBackedOperation("GetSiteCollectionUpgradeStatus", (ISearchServiceApplication serviceApplication) => serviceApplication.SetSiteCollectionUpgradeStatus(tenantId, spSiteId, status, statusChangeSequence, out l_originalStatus, out l_newStatusChangeSequence));
		originalStatus = l_originalStatus;
		newStatusChangeSequence = l_newStatusChangeSequence;
		return result;
	}

	public List<AuthorityPage> GetAuthorityPages(SearchObjectOwner owner)
	{
		return DoWebServiceBackedOperation("GetAuthorityPages", (ISearchServiceApplication serviceApplication) => serviceApplication.GetAuthorityPages(owner));
	}

	public void AddAuthorityPage(SearchObjectOwner owner, string url, int level)
	{
		DoWebServiceBackedOperation("AddAuthorityPage", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.AddAuthorityPage(owner, url, level);
			return 1;
		});
	}

	public void DeleteAuthorityPage(SearchObjectOwner owner, string url)
	{
		DoWebServiceBackedOperation("DeleteAuthorityPage", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DeleteAuthorityPage(owner, url);
			return 1;
		});
	}

	public void UpdateAuthorityPageUrl(SearchObjectOwner owner, string oldUrl, string newUrl)
	{
		DoWebServiceBackedOperation("UpdateAuthorityPageUrl", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.UpdateAuthorityPageUrl(owner, oldUrl, newUrl);
			return 1;
		});
	}

	public List<DemotedSite> GetDemotedSites(SearchObjectOwner owner)
	{
		return DoWebServiceBackedOperation("GetDemotedSites", (ISearchServiceApplication serviceApplication) => serviceApplication.GetDemotedSites(owner));
	}

	public void AddDemotedSite(SearchObjectOwner owner, string url)
	{
		DoWebServiceBackedOperation("AddDemotedSite", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.AddDemotedSite(owner, url);
			return 1;
		});
	}

	public void DeleteDemotedSite(SearchObjectOwner owner, string url)
	{
		DoWebServiceBackedOperation("DeleteDemotedSite", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DeleteDemotedSite(owner, url);
			return 1;
		});
	}

	public List<string> GetQuerySuggestionCandidates(SearchObjectOwner owner, Guid sourceId)
	{
		return DoWebServiceBackedOperation("GetQuerySuggestionCandidates", (ISearchServiceApplication serviceApplication) => serviceApplication.GetQuerySuggestionCandidates(owner, sourceId));
	}

	public List<int> GetLanguageResources(SearchObjectOwner owner)
	{
		return DoWebServiceBackedOperation("GetLanguageResources", (ISearchServiceApplication serviceApplication) => serviceApplication.GetLanguageResources(owner));
	}

	public List<LanguageResourcePhrase> GetLanguagePhrases(SearchObjectOwner owner, LanguageResourceType type, CultureInfo culture)
	{
		return DoWebServiceBackedOperation("GetLanguagePhrases", (ISearchServiceApplication serviceApplication) => serviceApplication.GetLanguagePhrases(owner, type, culture));
	}

	public void AddLanguageResourcePhrase(SearchObjectOwner owner, LanguageResourcePhrase languageResourcePhrase)
	{
		DoWebServiceBackedOperation("AddLanguageResourcePhrase", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.AddLanguageResourcePhrase(owner, languageResourcePhrase);
			return 1;
		});
	}

	public void RemoveLanguageResourcePhrase(SearchObjectOwner owner, LanguageResourcePhrase languageResourcePhrase)
	{
		DoWebServiceBackedOperation("RemoveLanguageResourcePhrase", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.RemoveLanguageResourcePhrase(owner, languageResourcePhrase);
			return 1;
		});
	}

	public bool IsQuerySuggestionEnabled(SearchObjectOwner owner)
	{
		return DoWebServiceBackedOperation("IsQuerySuggestionEnabled", (ISearchServiceApplication serviceApplication) => serviceApplication.IsQuerySuggestionEnabled(owner));
	}

	public void SetQuerySuggestionEnabled(SearchObjectOwner owner, bool fEnabled)
	{
		DoWebServiceBackedOperation("SetQuerySuggestionEnabled", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.SetQuerySuggestionEnabled(owner, fEnabled);
			return 1;
		});
	}

	public List<RankingModel> GetRankingModels(SearchObjectOwner owner, RankingFilter rankingFilter)
	{
		return DoWebServiceBackedOperation("GetRankingModels", (ISearchServiceApplication serviceApplication) => serviceApplication.GetRankingModels(owner, rankingFilter));
	}

	public void AddRankingModel(SearchObjectOwner owner, RankingModel model)
	{
		DoWebServiceBackedOperation("AddRankingModel", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.AddRankingModel(owner, model);
			return 1;
		});
	}

	public void UpdateRankingModel(SearchObjectOwner owner, RankingModel model)
	{
		DoWebServiceBackedOperation("UpdateRankingModel", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.UpdateRankingModel(owner, model);
			return 1;
		});
	}

	public void RemoveRankingModel(SearchObjectOwner owner, RankingModel model)
	{
		DoWebServiceBackedOperation("RemoveRankingModel", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.RemoveRankingModel(owner, model);
			return 1;
		});
	}

	public void MakeDefaultRankingModel(SearchObjectOwner owner, RankingModel model)
	{
		DoWebServiceBackedOperation("MakeDefaultRankingModel", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.MakeDefaultRankingModel(owner, model);
			return 1;
		});
	}

	public List<QueryClientTypeMapping> GetQueryClientTypeMappings(SearchObjectOwner owner)
	{
		return DoWebServiceBackedOperation("GetQueryClientTypeMappings", (ISearchServiceApplication serviceApplication) => serviceApplication.GetQueryClientTypeMappings(owner));
	}

	public QueryClientTypeMapping GetQueryClientTypeMappingById(int clientTypeId, SearchObjectOwner owner)
	{
		return DoWebServiceBackedOperation("GetQueryClientTypeMappingById", (ISearchServiceApplication serviceApplication) => serviceApplication.GetQueryClientTypeMappingById(clientTypeId, owner));
	}

	public QueryClientTypeMapping GetQueryClientTypeMappingByName(string clientType, SearchObjectOwner owner)
	{
		return DoWebServiceBackedOperation("GetQueryClientTypeMappingByName", (ISearchServiceApplication serviceApplication) => serviceApplication.GetQueryClientTypeMappingByName(clientType, owner));
	}

	public List<QueryClientTypeMapping> GetQueryClientTypeMappingsByThrottlingTier(QueryThrottlingTier tier, SearchObjectOwner owner)
	{
		return DoWebServiceBackedOperation("GetQueryClientTypeMappingsByThrottlingTier", (ISearchServiceApplication serviceApplication) => serviceApplication.GetQueryClientTypeMappingsByThrottlingTier(tier, owner));
	}

	public void CommitQueryClientTypeMapping(QueryClientTypeMapping clientTypeMapping)
	{
		DoWebServiceBackedOperation("AddQueryClientTypeMapping", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.CommitQueryClientTypeMapping(clientTypeMapping);
			return 1;
		});
	}

	public void DeleteQueryClientTypeMapping(QueryClientTypeMapping clientTypeMapping)
	{
		DoWebServiceBackedOperation("DeleteQueryClientTypeMapping", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DeleteQueryClientTypeMapping(clientTypeMapping);
			return 1;
		});
	}

	public bool IsQueryThrottlingEnabled()
	{
		return DoWebServiceBackedOperation("IsQueryThrottlingEnabled", (ISearchServiceApplication serviceApplication) => serviceApplication.IsQueryThrottlingEnabled());
	}

	public void SendAnalyticsUsageEvents(IList<AnalyticsUsageEvent> entriesList)
	{
		DoWebServiceBackedOperation("SendAnalyticsUsageEvents", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.SendAnalyticsUsageEvents(entriesList);
			return 1;
		});
	}

	public void SendAnalyticsSignals(IList<AnalyticsSignal> signals)
	{
		DoWebServiceBackedOperation("SendAnalyticsSignals", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.SendAnalyticsSignals(signals);
			return 1;
		});
	}

	public SignalStoreResult SendAnalyticsSignals(IList<AnalyticsSignal> signals, SignalStoreArguments arguments)
	{
		return DoWebServiceBackedOperation("SendAnalyticsSignalsWithArguments", (ISearchServiceApplication serviceApplication) => serviceApplication.SendAnalyticsSignals(signals, arguments));
	}

	public AnalyticsItemData GetAnalyticsItemData(int eventType, Guid tenantId, Guid siteId, string itemId)
	{
		return DoWebServiceBackedOperation("GetAnalyticsItemData", delegate(ISearchServiceApplication serviceApplication)
		{
			string itemId2 = AnalyticsUtils.RemapUrl(siteId, itemId);
			return serviceApplication.GetAnalyticsItemData(eventType, tenantId, siteId, itemId2);
		});
	}

	public IList<AnalyticsItemData> GetAnalyticsItemsData(int eventType, Guid tenantId, Guid siteId, IList<string> itemIds)
	{
		return DoWebServiceBackedOperation("GetAnalyticsItemsData", delegate(ISearchServiceApplication serviceApplication)
		{
			List<string> list = new List<string>();
			foreach (string itemId in itemIds)
			{
				list.Add(AnalyticsUtils.RemapUrl(siteId, itemId));
			}
			return serviceApplication.GetAnalyticsItemsData(eventType, tenantId, siteId, list);
		});
	}

	public AnalyticsItemDataBatch GetGlobalAnalyticsItemDataBatch(int eventType, DateTime since, int batchSize, ContinuationTokenItemData token)
	{
		return DoWebServiceBackedOperation("GetGlobalAnalyticsItemDataBatch", (ISearchServiceApplication serviceApplication) => serviceApplication.GetGlobalAnalyticsItemDataBatch(eventType, since, batchSize, token));
	}

	public AnalyticsItemData GetRollupAnalyticsItemData(int eventType, Guid tenantId, Guid siteId, Guid scopeId)
	{
		return DoWebServiceBackedOperation("GetRollupAnalyticsItemData", (ISearchServiceApplication serviceApplication) => serviceApplication.GetRollupAnalyticsItemData(eventType, tenantId, siteId, scopeId));
	}

	public AnalyticsItemData GetTenantAnalyticsItemData(int eventType, Guid tenantId)
	{
		return DoWebServiceBackedOperation("GetTenantAnalyticsItemData", (ISearchServiceApplication serviceApplication) => serviceApplication.GetTenantAnalyticsItemData(eventType, tenantId));
	}

	public IList<QueryReportData> GetSearchReport(int reportType, Guid tenantId, Guid siteId, DateTime reportDate, bool bDaily, uint maxRows)
	{
		return DoWebServiceBackedOperation("GetSearchReport", (ISearchServiceApplication serviceApplication) => serviceApplication.GetSearchReport(reportType, tenantId, siteId, reportDate, bDaily, maxRows));
	}

	public AnalyticsTenantSettingsData GetRawAnayticsTenantSettings(Guid tenantId)
	{
		return DoWebServiceBackedOperation("GetRawAnayticsTenantSettings", (ISearchServiceApplication serviceApplication) => serviceApplication.GetRawAnayticsTenantSettings(tenantId));
	}

	public void UpsertRawAnalyticsTenantSettings(AnalyticsTenantSettingsData ts)
	{
		DoWebServiceBackedOperation("UpsertRawAnalyticsTenantSettings", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.UpsertRawAnalyticsTenantSettings(ts);
			return 1;
		});
	}

	public AnalyticsTenantSettingsDataBatch GetRawAnalyticsTenantSettingsBatch(int batchSize, Guid lastTenantId)
	{
		return DoWebServiceBackedOperation("GetRawAnalyticsTenantSettingsBatch", (ISearchServiceApplication serviceApplication) => serviceApplication.GetRawAnalyticsTenantSettingsBatch(batchSize, lastTenantId));
	}

	public AnalyticsTenantConfig GetAnalyticsTenantConfiguration(Guid tenantId)
	{
		return DoWebServiceBackedOperation("GetAnalyticsTenantConfiguration", (ISearchServiceApplication serviceApplication) => serviceApplication.GetAnalyticsTenantConfiguration(tenantId));
	}

	public AnalyticsEventTypeDefinition GetAnalyticsEventTypeDefinition(Guid tenantId, int eventType)
	{
		return DoWebServiceBackedOperation("GetAnalyticsEventTypeDefinition", (ISearchServiceApplication serviceApplication) => serviceApplication.GetAnalyticsEventTypeDefinition(tenantId, eventType));
	}

	public IList<AnalyticsEventTypeDefinition> GetAnalyticsEventTypeDefinitions(Guid tenantId, AnalyticsEventTypes filter)
	{
		return DoWebServiceBackedOperation("GetAnalyticsEventTypeDefinitions", (ISearchServiceApplication serviceApplication) => serviceApplication.GetAnalyticsEventTypeDefinitions(tenantId, filter));
	}

	public void DeleteAllUsageDataForTenant(Guid tenantId)
	{
		DoWebServiceBackedOperation("DeleteAllUsageDataForTenant", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DeleteAllUsageDataForTenant(tenantId);
			return 1;
		});
	}

	public void DeleteRecommendationsDataForTenant(Guid tenantId)
	{
		DoWebServiceBackedOperation("DeleteRecommendationsDataForTenant", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DeleteRecommendationsDataForTenant(tenantId);
			return 1;
		});
	}

	public void DeleteStandardEventUsageDataForTenant(Guid tenantId, int eventType)
	{
		DoWebServiceBackedOperation("DeleteStandardEventUsageDataForTenant", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DeleteStandardEventUsageDataForTenant(tenantId, eventType);
			return 1;
		});
	}

	public void DeleteCustomEventUsageDataForTenant(Guid tenantId, Guid appEventTypeId)
	{
		DoWebServiceBackedOperation("DeleteCustomEventUsageDataForTenant", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DeleteCustomEventUsageDataForTenant(tenantId, appEventTypeId);
			return 1;
		});
	}

	public void DeleteStandardEventUsageDataForSite(Guid tenantId, Guid siteId, int eventType)
	{
		DoWebServiceBackedOperation("DeleteStandardEventUsageDataForSite", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DeleteStandardEventUsageDataForSite(tenantId, siteId, eventType);
			return 1;
		});
	}

	public void DeleteCustomEventUsageDataForSite(Guid tenantId, Guid siteId, Guid appEventTypeId)
	{
		DoWebServiceBackedOperation("DeleteCustomEventUsageDataForSite", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.DeleteCustomEventUsageDataForSite(tenantId, siteId, appEventTypeId);
			return 1;
		});
	}

	public static ISearchServiceApplication GetProxy(SPServiceContext ServiceContext)
	{
		if (ServiceContext == null)
		{
			throw new ArgumentNullException("SPServiceContext");
		}
		SearchServiceApplicationProxy searchServiceApplicationProxy = (SearchServiceApplicationProxy)ServiceContext.GetDefaultProxy(typeof(SearchServiceApplicationProxy));
		if (null == searchServiceApplicationProxy)
		{
			throw new SearchServiceNotFoundException();
		}
		return searchServiceApplicationProxy;
	}

	private T DoImsServiceBackedOperation<T>(string operationName, WebServiceBackedOperation<T> webServiceCall)
	{
		return DoImsServiceBackedOperation(operationName, 120000, 120000, webServiceCall);
	}

	private T DoWebServiceBackedOperationRankTuner<T>(string operationName, WebServiceBackedOperation<T> webServiceCall)
	{
		return DoWebServiceBackedOperation(operationName, asService: false, 1800000, 1800000, webServiceCall);
	}

	private T DoWebServiceBackedOperation<T>(string operationName, WebServiceBackedOperation<T> webServiceCall)
	{
		return DoWebServiceBackedOperation(operationName, asService: false, 120000, 120000, webServiceCall);
	}

	private T DoWebServiceBackedOperation<T>(string operationName, bool asService, WebServiceBackedOperation<T> webServiceCall)
	{
		return DoWebServiceBackedOperation(operationName, asService, 120000, 120000, webServiceCall);
	}

	private T DoImsServiceBackedOperation<T>(string operationName, int timeoutInMilliseconds, int wcfTimeoutInMilliseconds, WebServiceBackedOperation<T> webServiceCall)
	{
		return DoWebServiceBackedOperation(operationName, asService: false, timeoutInMilliseconds, wcfTimeoutInMilliseconds, webServiceCall);
	}

	private T DoWebServiceBackedOperation<T>(string operationName, bool asService, int timeoutInMilliseconds, int wcfTimeoutInMilliseconds, WebServiceBackedOperation<T> webServiceCall)
	{
		if (DirectEndpointUri != null)
		{
			return DoDirectUriWsOp(webServiceCall, asService, timeoutInMilliseconds, wcfTimeoutInMilliseconds, DirectEndpointUri, operationName);
		}
		return DoSpLoadBalancedUriWsOp(webServiceCall, asService, timeoutInMilliseconds, wcfTimeoutInMilliseconds, operationName);
	}

	private T DoDirectUriWsOp<T>(WebServiceBackedOperation<T> webServiceCall, bool asService, int timeoutInMilliseconds, int wcfTimeoutInMilliseconds, Uri serviceUri, string operationName)
	{
		DateTime utcNow = DateTime.UtcNow;
		ULS.SendTraceTag(1684748665u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--Proxy Name:{1} EndPoint: {2}", operationName, base.Name, serviceUri.ToString());
		try
		{
			ISearchServiceApplication channel = GetChannel(serviceUri, asService);
			IContextChannel contextChannel = (IContextChannel)channel;
			contextChannel.OperationTimeout = ((wcfTimeoutInMilliseconds == 0) ? TimeSpan.MaxValue : new TimeSpan(0, 0, 0, 0, wcfTimeoutInMilliseconds));
			IChannel channel2 = (IChannel)channel;
			try
			{
				T result;
				using (new SPMonitoredScope(operationName))
				{
					result = webServiceCall(channel);
				}
				double totalMilliseconds = DateTime.UtcNow.Subtract(utcNow).TotalMilliseconds;
				ULS.SendTraceTag(1684748666u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--Id:{1} Elapsed Time: {2}  Proxy Name/ID: {3}/{4} EndPoint: {5}", operationName, string.Empty, totalMilliseconds.ToString(CultureInfo.InvariantCulture), base.Name, base.Id, serviceUri.ToString());
				channel2.Close();
				return result;
			}
			catch (FaultException<SearchServiceApplicationFault> ex)
			{
				ULS.SendTraceTag(1701602610u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--Error occured: {1}", operationName, ex.ToString());
				Microsoft.Office.Server.Search.Query.ExceptionUtilities.ThrowBackwardCompatibleException(ex);
				ThrowGenericQueryException(operationName);
				throw;
			}
			catch (FaultException<Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault> ex2)
			{
				Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleQueryPipelineFaultInSsaProxy(ex2, operationName);
				ThrowGenericQueryException(operationName);
				throw;
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(1684758832u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--Error occured: {1}", operationName, ex3.ToString());
				ThrowGenericQueryException(operationName);
				throw;
			}
			finally
			{
				if (channel2.State != CommunicationState.Closed)
				{
					channel2.Abort();
				}
			}
		}
		catch (Exception ex4)
		{
			Guid guid = ULS.CorrelationGet();
			string text = ex4.ToString();
			if (text.Length > 1536)
			{
				text = text.Substring(0, 1536);
			}
			ULSEvent.eventQueryError.Send(base.Id.ToString(), guid.ToString(), operationName, text);
			throw;
		}
	}

	private void TimedOut(string operationName, int timeout)
	{
		ULS.SendTraceTag(3410142u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--timed out after {1} ms", operationName, timeout);
		throw new InternalQueryErrorException();
	}

	private T DoSpLoadBalancedUriWsOp<T>(WebServiceBackedOperation<T> webServiceCall, bool asService, int timeoutInMilliseconds, int wcfTimeoutInMilliseconds, string operationName)
	{
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		T result = default(T);
		bool flag = false;
		bool flag2 = false;
		bool flag3 = true;
		HashSet<Uri> hashSet = null;
		int num = 0;
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium))
		{
			ULS.SendTraceTag(3410143u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "SearchServiceApplicationProxy::{0}--timeouts={1},{2}", operationName, timeoutInMilliseconds, wcfTimeoutInMilliseconds);
		}
		if (timeoutInMilliseconds == 0)
		{
			timeoutInMilliseconds = 120000;
		}
		if (timeoutInMilliseconds < wcfTimeoutInMilliseconds)
		{
			timeoutInMilliseconds = wcfTimeoutInMilliseconds;
		}
		if (wcfTimeoutInMilliseconds == 0)
		{
			wcfTimeoutInMilliseconds = int.MaxValue;
		}
		while (!flag)
		{
			SPServiceLoadBalancerContext sPServiceLoadBalancerContext = _LoadBalancer.BeginOperation();
			try
			{
				Uri endpointAddress = sPServiceLoadBalancerContext.EndpointAddress;
				string text = endpointAddress.ToString();
				ULS.SendTraceTag(1684758833u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--Proxy Name:{1} EndPoint: {2}", operationName, base.Name, text);
				ISearchServiceApplication channel = GetChannel(endpointAddress, asService);
				IContextChannel contextChannel = (IContextChannel)channel;
				long elapsedMilliseconds = stopwatch.ElapsedMilliseconds;
				long num2 = timeoutInMilliseconds - elapsedMilliseconds;
				if (num2 < 0)
				{
					TimedOut(operationName, timeoutInMilliseconds);
				}
				else if (num2 > wcfTimeoutInMilliseconds)
				{
					num2 = wcfTimeoutInMilliseconds;
				}
				IChannel channel2 = (IChannel)channel;
				try
				{
					if (flag3 && ProbeTimeout < num2 && IsProbeExpired(text))
					{
						if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium))
						{
							ULS.SendTraceTag(3483019u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "SearchServiceApplicationProxy::{0}--Probing endpoint: More than {1} ms since last invocation of endpoint {2}", operationName, ProbeInterval.ToString(CultureInfo.InvariantCulture), text);
						}
						using (new SPMonitoredScope("ssaProbe"))
						{
							contextChannel.OperationTimeout = TimeSpan.FromMilliseconds(ProbeTimeout);
							if (string.IsNullOrWhiteSpace(ProbeQuery))
							{
								channel.GetSearchApplicationName();
							}
							else
							{
								KeywordQueryProperties keywordQueryProperties = new KeywordQueryProperties(setDefaults: true);
								keywordQueryProperties.CorrelationId = ULS.CorrelationGet();
								keywordQueryProperties.QueryText = ProbeQuery;
								keywordQueryProperties.MaxKeywordQueryTextLength = 2048;
								keywordQueryProperties.StartRow = 0;
								keywordQueryProperties.RowLimit = 1;
								keywordQueryProperties.RowsPerPage = 1;
								KeywordQueryProperties properties = keywordQueryProperties;
								channel.Execute(properties);
							}
						}
						if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium))
						{
							ULS.SendTraceTag(3483020u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "SearchServiceApplicationProxy::{0}--Successful endpoint probe of {1} ({2} ms)", operationName, text, stopwatch.ElapsedMilliseconds - elapsedMilliseconds);
						}
						RecordSuccessfulInvocation(text);
					}
					flag2 = true;
					using (new SPMonitoredScope(operationName))
					{
						contextChannel.OperationTimeout = TimeSpan.FromMilliseconds(num2);
						result = webServiceCall(channel);
						RecordSuccessfulInvocation(text);
						flag = true;
					}
					long num3 = stopwatch.ElapsedMilliseconds - elapsedMilliseconds;
					ULS.SendTraceTag(1684758834u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--Id:{1} Elapsed Time: {2} Proxy Name/ID: {3}/{4} EndPoint: {5}", operationName, string.Empty, num3.ToString(CultureInfo.InvariantCulture), base.Name, base.Id, text);
					channel2.Close();
				}
				catch (TimeoutException ex)
				{
					ULS.SendTraceTag(1684758835u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--Error occured: {1}", operationName, ex.ToString());
					if (flag2)
					{
						if (sPServiceLoadBalancerContext != null)
						{
							sPServiceLoadBalancerContext.Status = SPServiceLoadBalancerStatus.Failed;
						}
						ProbeBeforeNextInvocation(text);
						ThrowGenericQueryException(operationName);
						throw;
					}
					flag3 = false;
				}
				catch (EndpointNotFoundException ex2)
				{
					ULS.SendTraceTag(1684758836u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--Error occured: {1}", operationName, ex2.ToString());
				}
				catch (FaultException<SearchServiceApplicationFault> ex3)
				{
					ULS.SendTraceTag(1701602611u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--Error occured: {1}", operationName, ex3.ToString());
					ProbeBeforeNextInvocation(text);
					Microsoft.Office.Server.Search.Query.ExceptionUtilities.ThrowBackwardCompatibleException(ex3);
					ThrowGenericQueryException(operationName);
					throw;
				}
				catch (FaultException<Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineFault> ex4)
				{
					ProbeBeforeNextInvocation(text);
					Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.HandleQueryPipelineFaultInSsaProxy(ex4, operationName);
					ThrowGenericQueryException(operationName);
					throw;
				}
				catch (Exception ex5)
				{
					ULS.SendTraceTag(1684758837u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "SearchServiceApplicationProxy::{0}--Error occured: {1}", operationName, ex5.ToString());
					if (sPServiceLoadBalancerContext != null && !operationName.Equals("RecordClick", StringComparison.OrdinalIgnoreCase))
					{
						sPServiceLoadBalancerContext.Status = SPServiceLoadBalancerStatus.Failed;
					}
					ProbeBeforeNextInvocation(text);
					ThrowGenericQueryException(operationName);
					throw;
				}
				finally
				{
					if (channel2.State != CommunicationState.Closed)
					{
						channel2.Abort();
					}
				}
				if (flag)
				{
					continue;
				}
				long elapsedMilliseconds2 = stopwatch.ElapsedMilliseconds;
				if (elapsedMilliseconds2 > timeoutInMilliseconds)
				{
					TimedOut(operationName, timeoutInMilliseconds);
				}
				if (hashSet != null)
				{
					if (hashSet.Contains(endpointAddress))
					{
						hashSet.Clear();
						if (num == 0)
						{
							num = 100;
						}
						else
						{
							num *= 2;
							if (num > 60000)
							{
								num = 60000;
							}
						}
						if (elapsedMilliseconds2 + num > timeoutInMilliseconds)
						{
							TimedOut(operationName, timeoutInMilliseconds);
						}
						Thread.Sleep(num);
					}
				}
				else
				{
					hashSet = new HashSet<Uri>();
					num = 0;
				}
				hashSet.Add(endpointAddress);
			}
			catch (Exception ex6)
			{
				Guid guid = ULS.CorrelationGet();
				string text2 = ex6.ToString();
				if (text2.Length > 1536)
				{
					text2 = text2.Substring(0, 1536);
				}
				ULSEvent.eventQueryError.Send(base.Id.ToString(), guid.ToString(), operationName, text2);
				throw;
			}
			finally
			{
				sPServiceLoadBalancerContext?.EndOperation();
			}
		}
		return result;
	}

	public DiscoveryActionStatus[] InvokeDiscoveryActions(Guid discoveryConsoleId, Guid rawPartitionId, DiscoveryAction[] actions, bool userInitiated)
	{
		throw new InvalidOperationException("Call InvokeDiscoveryActions that accepts SPSite");
	}

	internal DiscoveryActionStatus[] InvokeDiscoveryActions(SPSite discoveryConsole, DiscoveryAction[] actions)
	{
		bool userInitiated = true;
		if (discoveryConsole == null)
		{
			throw new ArgumentNullException("discoveryConsole");
		}
		if (SPContext.Current != null && SPContext.Current.Web != null && SPContext.Current.Web.CurrentUser != null)
		{
			userInitiated = true;
		}
		else
		{
			userInitiated = false;
		}
		SPAudit audit = discoveryConsole.Audit;
		audit.UseAuditFlagCache = true;
		if ((audit.AuditFlags & SPAuditMaskType.Search) != SPAuditMaskType.None)
		{
			StringBuilder stringBuilder = new StringBuilder();
			for (int i = 0; i < actions.Length; i++)
			{
				stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "CaseId='{0}';FederationId='{1}';ContainerId='{2}';ActionType='{3}'", actions[i].CaseId.ToString(), actions[i].FederationId.ToString(), actions[i].ContainerId, actions[i].ActionType);
			}
			audit.WriteAuditEvent(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Discovery_AuditEventInvokeDiscoveryActions), Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Discovery_AuditSourceInvokeDiscoveryActions), SPContext.Current.Web.CurrentUser.ID, stringBuilder.ToString());
		}
		Guid rawPartitionId = GetRawPartitionId(discoveryConsole);
		return DoWebServiceBackedOperation("InvokeDiscoveryActions", (ISearchServiceApplication serviceApplication) => serviceApplication.InvokeDiscoveryActions(discoveryConsole.ID, rawPartitionId, actions, userInitiated));
	}

	public DiscoverySource[] ValidateSources(Guid discoveryConsoleId, Guid rawPartitionId, string sourceType, string filter, Dictionary<string, string> properties)
	{
		return DoWebServiceBackedOperation("ValidateSources", (ISearchServiceApplication serviceApplication) => serviceApplication.ValidateSources(discoveryConsoleId, rawPartitionId, sourceType, filter, properties));
	}

	public DiscoverySource[] ValidateSources(SPSite discoveryConsole, string sourceType, string filter, Dictionary<string, string> properties)
	{
		if (discoveryConsole == null)
		{
			throw new ArgumentNullException("discoveryConsole");
		}
		return ValidateSources(discoveryConsole.ID, GetRawPartitionId(discoveryConsole), sourceType, filter, properties);
	}

	public DiscoveryAction[] GetDiscoveryActions(Guid rawPartitionId)
	{
		return DoWebServiceBackedOperation("GetDiscoveryActions", (ISearchServiceApplication serviceApplication) => serviceApplication.GetDiscoveryActions(rawPartitionId));
	}

	public DiscoveryAction[] GetDiscoveryActions()
	{
		return GetDiscoveryActions(Guid.Empty);
	}

	public void ReportDiscoveryActionStatus(Guid rawPartitionId, DiscoveryActionStatus[] status)
	{
		DoWebServiceBackedOperation("ReportDiscoveryActionStatus", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.ReportDiscoveryActionStatus(rawPartitionId, status);
			return 1;
		});
	}

	public void ReportDiscoveryActionStatus(DiscoveryActionStatus[] status)
	{
		ReportDiscoveryActionStatus(Guid.Empty, status);
	}

	public DiscoveryActionStatus[] GetAllStatus(Guid rawPartitionId)
	{
		return DoWebServiceBackedOperation("GetAllStatus", (ISearchServiceApplication serviceApplication) => serviceApplication.GetAllStatus(rawPartitionId));
	}

	public DiscoveryActionStatus[] GetAllStatus()
	{
		return GetAllStatus(Guid.Empty);
	}

	public void ClearDiscoveryActions(Guid discoveryConsoleId, Guid rawPartitionId, Guid[] actionIds)
	{
		throw new InvalidOperationException("Call ClearDiscoveryActions that accepts SPSite");
	}

	public void ClearDiscoveryActions(SPSite discoveryConsole, Guid[] actionIds)
	{
		if (discoveryConsole == null)
		{
			throw new ArgumentNullException("discoveryConsole");
		}
		SPAudit audit = discoveryConsole.Audit;
		audit.UseAuditFlagCache = true;
		int num = 3950;
		if ((audit.AuditFlags & SPAuditMaskType.Search) != SPAuditMaskType.None)
		{
			StringBuilder stringBuilder = new StringBuilder();
			for (int i = 0; i < actionIds.Length; i++)
			{
				stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "actionId='{0}'", new object[1] { actionIds[i].ToString() });
				if (stringBuilder.Length > num)
				{
					WriteAuditData(audit, stringBuilder.ToString());
					stringBuilder.Length = 0;
				}
			}
			if (stringBuilder.Length > 0)
			{
				WriteAuditData(audit, stringBuilder.ToString());
			}
		}
		Guid rawPartitionId = GetRawPartitionId(discoveryConsole);
		DoWebServiceBackedOperation("ClearDiscoveryActions", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.ClearDiscoveryActions(discoveryConsole.ID, rawPartitionId, actionIds);
			return 1;
		});
	}

	private void WriteAuditData(SPAudit audit, string auditData)
	{
		if (SPContext.Current != null && SPContext.Current.Web != null)
		{
			audit.WriteAuditEvent(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Discovery_AuditEventClearDiscoveryActions), Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Discovery_AuditSourceClearDiscoveryActions), SPContext.Current.Web.CurrentUser.ID, auditData);
		}
		else
		{
			audit.WriteAuditEvent(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Discovery_AuditEventClearDiscoveryActions), Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Discovery_AuditSourceClearDiscoveryActions), auditData);
		}
	}

	public void ClearOldDiscoveryActions()
	{
		DoWebServiceBackedOperation("ClearOldDiscoveryActions", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.ClearOldDiscoveryActions();
			return 1;
		});
	}

	public Dictionary<string, long> GetNonIndexableItemStatistics(Guid partitionId, Guid discoveryConsoleId, string[] mailboxes, Dictionary<string, string> federationSettings)
	{
		return DoWebServiceBackedOperation("GetNonIndexableItemStatistics", (ISearchServiceApplication serviceApplication) => serviceApplication.GetNonIndexableItemStatistics(partitionId, discoveryConsoleId, mailboxes, federationSettings));
	}

	internal Dictionary<string, long> GetNonIndexableItemStatistics(SPSite discoveryConsole, string[] mailboxes, Dictionary<string, string> federationSettings)
	{
		if (discoveryConsole == null)
		{
			throw new ArgumentNullException("discoveryConsole");
		}
		return GetNonIndexableItemStatistics(GetRawPartitionId(discoveryConsole), discoveryConsole.ID, mailboxes, federationSettings);
	}

	private Guid GetRawPartitionId(SPSite site)
	{
		Guid siteSubscriptionId = Guid.Empty;
		if (site.SiteSubscription != null)
		{
			siteSubscriptionId = site.SiteSubscription.Id;
		}
		return SPServiceApplicationProxyUtilities.GetRawPartitionId(this, siteSubscriptionId);
	}

	private FederationConfig CreateExchangeConfig()
	{
		SourceRecord sourceRecord = null;
		try
		{
			SearchObjectOwner owner = new SearchObjectOwner(SearchObjectLevel.SPSite, SPContext.Current.Web);
			sourceRecord = new SourceRecord();
			sourceRecord.Active = true;
			sourceRecord.ConnectionUrlTemplate = "";
			sourceRecord.Name = Microsoft.Office.Server.Search.Administration.Query.SearchProvider.ExchangeSearchProviderName;
			sourceRecord.ProviderId = Microsoft.Office.Server.Search.Administration.Query.SearchProvider.ExchangeSearchProviderGuid;
			sourceRecord.MaximumResponseLength = int.MaxValue;
			sourceRecord.Owner = owner;
			sourceRecord.ConnectionTimeout = 100000;
			sourceRecord.CreatedDate = DateTime.UtcNow;
			sourceRecord.LastModifiedDate = DateTime.UtcNow;
			AddResultSource(sourceRecord);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1365078u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "SearchServiceApplication::DiscoveryManager--Exception when creating Exchange source: {0}", ex.ToString());
			return null;
		}
		return GetFederationConfigFromSource(sourceRecord);
	}

	private static FederationConfig GetFederationConfigFromSource(SourceRecord source)
	{
		FederationConfig federationConfig = new FederationConfig();
		federationConfig.Id = source.Id;
		federationConfig.Type = DiscoveryFederationConstants.ExchangeFederationType;
		federationConfig.WebserviceUrl = source.ConnectionUrlTemplate;
		return federationConfig;
	}

	public List<Uri> GetCtsEndpointAddresses()
	{
		return DoWebServiceBackedOperation("GetCtsEndpointAddresses", (ISearchServiceApplication serviceApplication) => serviceApplication.GetCtsEndpointAddresses());
	}

	internal void InvokeSubmitDocumentPreviewMetadata(Guid tenantId, Guid documentId, long searchDocId, PreviewMetadataInfo previewMetadataInfo)
	{
		DoWebServiceBackedOperation("SubmitDocumentPreviewMetadata", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.SubmitDocumentPreviewMetadata(tenantId, documentId, searchDocId, previewMetadataInfo);
			return 0;
		});
	}

	public void SubmitDocumentPreviewMetadata(Guid tenantId, Guid documentId, long searchDocumentId, PreviewMetadataInfo previewMetadataInfo)
	{
		InvokeSubmitDocumentPreviewMetadata(tenantId, documentId, searchDocumentId, previewMetadataInfo);
	}

	public IEnumerable<byte[]> ValidContentEncryptionCertificates(Guid tenantId)
	{
		ULS.SendTraceTag(7124246u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Content Push encryption (proxy): Getting certificates for tenant {0} with user '{1}'", tenantId, SearchServiceApplication.GetCurrentUserString());
		return DoWebServiceBackedOperation("ValidContentEncryptionCertificates", asService: true, delegate(ISearchServiceApplication serviceApplication)
		{
			List<byte[]> list = serviceApplication.ValidContentEncryptionCertificates(tenantId).ToList();
			ULS.SendTraceTag(7124247u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Content Push encryption (proxy): Found {0} certificates for tenant {1} with user '{2}'", list.Count(), tenantId, SearchServiceApplication.GetCurrentUserString());
			return list;
		});
	}

	public List<string> GetEmailDigestRecipients(Guid? tenantId)
	{
		return DoWebServiceBackedOperation("GetEmailDigestRecipients", (ISearchServiceApplication serviceApplication) => serviceApplication.GetEmailDigestRecipients(tenantId));
	}

	public void UpdateEmailDigestSentTime(List<string> updatedPeople, Guid? tenantId)
	{
		DoWebServiceBackedOperation("UpdateEmailDigestSentTime", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.UpdateEmailDigestSentTime(updatedPeople, tenantId);
			return 0;
		});
	}

	public List<ViralNotificationRecipient> GetViralNotificationRecipients(Guid? tenantId)
	{
		return DoWebServiceBackedOperation("GetViralNotificationRecipients", (ISearchServiceApplication serviceApplication) => serviceApplication.GetViralNotificationRecipients(tenantId));
	}

	public void UpdateViralNotificationSentTime(List<string> updatedPeople, Guid? tenantId)
	{
		DoWebServiceBackedOperation("UpdateViralNotificationSentTime", delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.UpdateViralNotificationSentTime(updatedPeople, tenantId);
			return 0;
		});
	}

	internal bool CheckAdminAccess()
	{
		SPAppRequestContext current = SPAppRequestContext.Current;
		if (current != null)
		{
			bool flag = false;
			SPServiceContext current2 = SPServiceContext.Current;
			if (current2 != null)
			{
				if (current.HasFullControl(current2))
				{
					SPAppPrincipal appPrincipal = current.GetAppPrincipal(current2);
					ULS.SendTraceTag(7082452u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Manage push tenant: admin access granted for full control app: appId={0}, clientId={1}, appOnly={2}, appPrincipal={3}", current.AppIdentifier, current.ClientId, current.IsAppOnlyRequest, (appPrincipal == null) ? "(null)" : appPrincipal.DisplayName);
					flag = true;
				}
				if (!flag)
				{
					SPAppPrincipal appPrincipal2 = current.GetAppPrincipal(current2);
					if (appPrincipal2 != null)
					{
						SPAppPrincipalPermissionsManager sPAppPrincipalPermissionsManager = new SPAppPrincipalPermissionsManager(SPContext.Current.Web);
						SPAppPrincipalPermissionKind appPrincipalSiteSubscriptionContentPermission = sPAppPrincipalPermissionsManager.GetAppPrincipalSiteSubscriptionContentPermission(appPrincipal2);
						flag = appPrincipalSiteSubscriptionContentPermission == SPAppPrincipalPermissionKind.Manage || appPrincipalSiteSubscriptionContentPermission == SPAppPrincipalPermissionKind.FullControl;
						ULS.SendTraceTag(8239324u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Manage push tenant: admin access granted for app with tenant manage/full control permission: appId={0}, clientId={1}, appOnly={2}, appPrincipal={3}", current.AppIdentifier, current.ClientId, current.IsAppOnlyRequest, appPrincipal2.DisplayName);
					}
				}
			}
			if (!flag)
			{
				return false;
			}
			if (current.IsAppOnlyRequest)
			{
				return true;
			}
		}
		bool isTenantAdmin = false;
		SPContext current3 = SPContext.Current;
		SPSite currentSite = current3.Site;
		string currentUser = current3.Site.RootWeb.CurrentUser.LoginName;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			CheckTenantAdminAccess(currentSite, currentUser, out isTenantAdmin);
		});
		ULS.SendTraceTag(7082453u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Manage push tenant: admin access for user {0} based on access rights to tenant admin page: {1}", currentUser, isTenantAdmin ? "granted" : "denied");
		return isTenantAdmin;
	}

	[FaultContract(typeof(SearchServiceApplicationFault))]
	[OperationContract]
	public void PreparePushTenant(PushTenantInformation tenantInfo)
	{
		PreparePushTenantInternal(tenantInfo, isOmAccess: false);
	}

	internal void PreparePushTenantInternal(PushTenantInformation tenantInfo, bool isOmAccess)
	{
		if (!isOmAccess && !CheckAdminAccess())
		{
			throw new UnauthorizedAccessException("PreparePushTenant operation must be performed by tenant admin.");
		}
		DoWebServiceBackedOperation("PreparePushTenant", asService: true, delegate(ISearchServiceApplication serviceApplication)
		{
			serviceApplication.PreparePushTenant(tenantInfo);
			return 0;
		});
	}

	[FaultContract(typeof(SearchServiceApplicationFault))]
	[OperationContract]
	public PushTenantServiceInfo GetPushServiceInfo(Guid siteSubscriptionId)
	{
		return DoWebServiceBackedOperation("GetPushServiceInfo", asService: true, (ISearchServiceApplication serviceApplication) => serviceApplication.GetPushServiceInfo(siteSubscriptionId));
	}
}
