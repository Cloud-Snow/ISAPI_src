using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Diagnostics.Events;
using System.Diagnostics.SFEvents;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Threading;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Monitoring;

[Guid("EEE6E445-463C-470A-A8D1-5ECB8367B983")]
[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class TraceDiagnosticsProvider : SPDiagnosticsProvider
{
	private const string SessionName = "OfficeSearchHealthSession";

	internal const string QueryTagsOrigin_Proxy = "Proxy";

	internal const string QueryTagsOrigin_OM = "OM";

	internal const string QueryTagsOrigin_IMS = "IMS";

	internal const string QueryHealthMonitoringLatencyTrendUseAggregation = "qhm_LatencyTrendUseAggregation";

	internal const string QueryHealthMonitoringLatencyTrendBucketMs = "qhm_LatencyTrendBucketMs";

	internal const string QueryHealthMonitoringLatencyTrendReportComponent = "qhm_LatencyTrendReportComponent";

	internal const string QueryHealthMonitoringBufferFlushThreshold = "qhm_BufferFlushThreshold";

	internal const string QueryHealthMonitoringAggregationIntervalMinutes = "qhm_AggregationIntervalMinutes";

	internal const string QueryHealthMonitoringAggregationFilters = "qhm_AggregationFilters";

	internal const string QueryHealthMonitoringMaxSizeMb = "qhm_MaxSizeMB";

	internal const string QueryHealthMonitoringRetentionPeriodDays = "qhm_RetentionPeriodDays";

	internal const string QueryHealthMonitoringPersistDiagnosticsCounters = "qhm_PersistDiagnosticsCounters";

	internal const string QueryHealthMonitoringSubFlowCategories = "qhm_SubFlowCategories";

	internal const string QueryHealthMonitoringOverallQueryLatencySuffix = "Overall";

	internal const string QueryHealthMonitoringQueryLatencyTrendSuffix = "Trend";

	internal const string QueryHealthMonitoringFederatedQueryLatencySuffix = "Flow";

	internal const string QueryHealthMonitoringSubFlowSuffix = "SubFlow";

	internal const string QueryHealthMonitoringIndexEngineQueryLatencySuffix = "IndexEngine";

	internal const string QueryHealthMonitoringQueryTagsSuffix = "QueryTags";

	internal const string QueryHealthMonitoringFeedRateSuffix = "FeedRate";

	internal const string QueryHealthMonitoringDiagnosticsCountersSuffix = "Counters";

	private const int SettingsUpdateTimeIntervalMinutes = 30;

	private readonly Guid SearchEtwProviderGuid = new Guid("C8263AFE-83A5-448C-878C-1E5F5D1C4252");

	private readonly Guid SfSearchEtwProviderGuid = new Guid("6aa8a41d-229d-42e8-a45e-49dd4f7f6e09");

	private static List<Microsoft.Office.Server.Search.Monitoring.ITraceAggregator> aggregators = new List<Microsoft.Office.Server.Search.Monitoring.ITraceAggregator>();

	private static readonly HashSet<Type> SfAggregatorTypes = new HashSet<Type>
	{
		typeof(Microsoft.Office.Server.Search.Monitoring.FlowTraceAggregator),
		typeof(Microsoft.Office.Server.Search.Monitoring.SubFlowTraceAggregator),
		typeof(Microsoft.Office.Server.Search.Monitoring.IndexLookupQueryTraceAggregator),
		typeof(Microsoft.Office.Server.Search.Monitoring.IndexEngineQueryTraceAggregator),
		typeof(Microsoft.Office.Server.Search.Monitoring.FeedRateTraceAggregator),
		typeof(Microsoft.Office.Server.Search.Monitoring.DictionaryDeploymentEventAggregator),
		typeof(Microsoft.Office.Server.Search.Monitoring.WordBreakerMonitoringEventAggregator)
	};

	private static bool aggregatorsCreated = false;

	private static bool isListening = false;

	private static Dictionary<Microsoft.Office.Server.Search.Monitoring.NGenWrapper<Guid>, Microsoft.Office.Server.Search.Monitoring.NGenWrapper<bool>> verboseQueryMonitoringMap = new Dictionary<Microsoft.Office.Server.Search.Monitoring.NGenWrapper<Guid>, Microsoft.Office.Server.Search.Monitoring.NGenWrapper<bool>>();

	private static Dictionary<Microsoft.Office.Server.Search.Monitoring.NGenWrapper<Guid>, Microsoft.Office.Server.Search.Monitoring.NGenWrapper<bool>> verboseSubFlowTimingMap = new Dictionary<Microsoft.Office.Server.Search.Monitoring.NGenWrapper<Guid>, Microsoft.Office.Server.Search.Monitoring.NGenWrapper<bool>>();

	private static object verboseQueryMonitoringMapLock = new object();

	private static object verboseSubFlowTimingMapLock = new object();

	private DateTime m_lastFlushDurationWarningTime = DateTime.Now;

	internal static readonly string[] QueryHealthMonitoringConfigurableComponents = new string[6] { "Overall", "Trend", "Flow", "SubFlow", "IndexEngine", "Counters" };

	internal static readonly string[] QueryHealthMonitoringComponents = new string[7] { "Overall", "Trend", "Flow", "SubFlow", "IndexEngine", "QueryTags", "Counters" };

	private static Dictionary<Guid, Dictionary<string, QueryHealthMonitoringSettings>> settingsMap = new Dictionary<Guid, Dictionary<string, QueryHealthMonitoringSettings>>();

	private static object settingsMapLock = new object();

	private static DateTime lastSettingUpdateTime = DateTime.MinValue;

	private static ConcurrentDictionary<Guid, bool> persistDiagnosticsCountersMap = new ConcurrentDictionary<Guid, bool>();

	private static ConcurrentDictionary<Guid, HashSet<string>> querySubFlowLoggingMap = new ConcurrentDictionary<Guid, HashSet<string>>();

	private List<SPColumnDefinition> dummyColumns;

	public static string QueryHealthMonitoringVerbose => "qhm_VerboseMonitoring";

	public static string QueryHealthMonitoringVerboseFilterValues => "qhm_VerboseMonitoringFilterValues";

	public static string QueryHealthMonitoringVerboseLatencyThresholdMs => "qhm_VerboseLatencyThresholdMs";

	public override string TableName => "TraceDiagnosticsDummy";

	public override IList<SPColumnDefinition> Columns
	{
		get
		{
			if (dummyColumns == null)
			{
				dummyColumns = new List<SPColumnDefinition>();
				dummyColumns.Add(new SPColumnDefinition("dummy", SqlDbType.Int));
			}
			return dummyColumns;
		}
	}

	private static string JobName => "Search Health Monitoring - Trace Events";

	public TraceDiagnosticsProvider()
	{
		Init();
	}

	public TraceDiagnosticsProvider(string title, string name, string schedule, SPService service)
		: base(title, name, schedule, service, SPJobLockType.None)
	{
		Init();
	}

	private void Init()
	{
		base.MaxTotalSizeInBytes = 12900000000L;
		base.IsDisabled = false;
	}

	public override void Sync()
	{
		ensureListening();
		foreach (SearchServiceApplication activeSearchServiceApplication in getActiveSearchServiceApplications())
		{
			lock (verboseQueryMonitoringMapLock)
			{
				verboseQueryMonitoringMap[activeSearchServiceApplication.Id] = activeSearchServiceApplication.VerboseQueryMonitoring;
			}
			lock (verboseSubFlowTimingMapLock)
			{
				Guid guid = new Guid(activeSearchServiceApplication.ApplicationName);
				verboseSubFlowTimingMap[guid] = activeSearchServiceApplication.VerboseSubFlowTiming;
			}
		}
		if (SyncAggregatorSettings())
		{
			foreach (Microsoft.Office.Server.Search.Monitoring.ITraceAggregator aggregator in aggregators)
			{
				aggregator.UpdateSettings(this);
			}
		}
		if (aggregators == null)
		{
			return;
		}
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		foreach (Microsoft.Office.Server.Search.Monitoring.ITraceAggregator aggregator2 in aggregators)
		{
			try
			{
				aggregator2.Flush(this);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1644381u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Trace aggregator enountered an exception while attempting to flush data: {0}", ex.ToString());
			}
		}
		stopwatch.Stop();
		if (stopwatch.ElapsedMilliseconds > 120000)
		{
			DateTime now = DateTime.Now;
			TimeSpan timeSpan = TimeSpan.FromMinutes(10.0);
			if (now.Subtract(m_lastFlushDurationWarningTime) > timeSpan)
			{
				ULS.SendTraceTag(906386u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, $"TraceDiagnosticsprovider Flush took too long - {stopwatch.ElapsedMilliseconds} ms. Consider turning off verbose monitoring to reduce amount of data to be persisted to the logging db");
			}
		}
	}

	internal static bool SyncAggregatorSettings()
	{
		DateTime now = DateTime.Now;
		lock (settingsMapLock)
		{
			if (now.Subtract(lastSettingUpdateTime).TotalMinutes < 30.0)
			{
				return false;
			}
		}
		try
		{
			foreach (SearchServiceApplication activeSearchServiceApplication in getActiveSearchServiceApplications())
			{
				ReadAggregatorSettings(activeSearchServiceApplication);
			}
			foreach (SearchServiceApplicationProxy searchServiceApplicationProxy in getSearchServiceApplicationProxies())
			{
				ReadAggregatorSettings(searchServiceApplicationProxy);
			}
			lock (settingsMapLock)
			{
				lastSettingUpdateTime = now;
			}
			return true;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1451401u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Exception when reading aggregator settings: {0}", ex.ToString());
		}
		return false;
	}

	private static void ReadAggregatorSettings(SearchServiceApplication searchApp)
	{
		ReadAggregatorSettings(searchApp, searchApp.Id);
		bool persistDiagnosticsCounters = (bool)searchApp.GetSetting(string.Format("Config:{0}", "qhm_PersistDiagnosticsCounters"));
		persistDiagnosticsCountersMap.AddOrUpdate(searchApp.Id, persistDiagnosticsCounters, (Guid key, bool oldValue) => persistDiagnosticsCounters);
		string text = (string)searchApp.GetSetting(string.Format("Config:{0}", "qhm_SubFlowCategories"));
		if (string.IsNullOrWhiteSpace(text))
		{
			return;
		}
		HashSet<string> subFlowSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
		string[] array = text.Split(';');
		foreach (string text2 in array)
		{
			if (!string.IsNullOrWhiteSpace(text2))
			{
				subFlowSet.Add(text2);
			}
		}
		querySubFlowLoggingMap.AddOrUpdate(searchApp.Id, subFlowSet, (Guid key, HashSet<string> oldValue) => subFlowSet);
	}

	private static void ReadAggregatorSettings(SearchServiceApplicationProxy searchAppProxy)
	{
		ReadAggregatorSettings(searchAppProxy, searchAppProxy.Id);
	}

	private static void ReadAggregatorSettings(ISearchHealthMonitoringServiceApplication searchApp, Guid id)
	{
		Dictionary<string, QueryHealthMonitoringSettings> queryHealthMonitoringSettingsForComponents = searchApp.GetQueryHealthMonitoringSettingsForComponents(QueryHealthMonitoringComponents);
		string[] queryHealthMonitoringComponents = QueryHealthMonitoringComponents;
		foreach (string text in queryHealthMonitoringComponents)
		{
			QueryHealthMonitoringSettings settings = queryHealthMonitoringSettingsForComponents[text];
			UpdateAggregatorSettings(id, text, settings);
		}
	}

	internal static void UpdateAggregatorSettings(Guid applicationId, string componentName, QueryHealthMonitoringSettings settings)
	{
		if (settings == null)
		{
			return;
		}
		lock (settingsMapLock)
		{
			if (!settingsMap.ContainsKey(applicationId))
			{
				settingsMap[applicationId] = new Dictionary<string, QueryHealthMonitoringSettings>();
			}
			settingsMap[applicationId][componentName] = settings;
		}
	}

	internal static QueryHealthMonitoringSettings GetAggregatorSettings(Guid applicationId, string componentName)
	{
		SyncAggregatorSettings();
		QueryHealthMonitoringSettings value = new QueryHealthMonitoringSettings();
		lock (settingsMapLock)
		{
			if (settingsMap.TryGetValue(applicationId, out var value2))
			{
				value2.TryGetValue(componentName, out value);
			}
		}
		return value;
	}

	internal static HashSet<string> GetSubFlowLoggingCategories(Guid applicationId)
	{
		if (!querySubFlowLoggingMap.TryGetValue(applicationId, out var value))
		{
			return null;
		}
		return value;
	}

	internal void UpdateServiceApplicationHealthStats()
	{
		new List<SearchServiceApplication>();
		foreach (SearchServiceApplication activeSearchServiceApplication in getActiveSearchServiceApplications())
		{
			Microsoft.Office.Server.Search.Monitoring.DataAccess.GetApplicationHealth(this, activeSearchServiceApplication.Id, out var queriesPerMinute, out var crawlDocsPerSecond);
			Microsoft.Office.Server.Search.Administration.SearchServiceApplicationMonitoring monitoring = activeSearchServiceApplication.Monitoring;
			monitoring.QueriesPerMinute = queriesPerMinute;
			monitoring.CrawlDocumentsPerSecond = crawlDocsPerSecond;
			try
			{
				monitoring.Update();
			}
			catch (SPConcurrencyException)
			{
				ULS.SendTraceTag(1684830008u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Monitorable, "Skipping health stats update on SearchServiceApplication {0} because of a conflicting concurrency on the Monitoring object.", activeSearchServiceApplication.Id);
			}
		}
	}

	public static bool IsVerboseQueryMonitoringEnabled(Guid applicationId)
	{
		bool result = false;
		lock (verboseQueryMonitoringMapLock)
		{
			if (verboseQueryMonitoringMap.ContainsKey(applicationId))
			{
				result = verboseQueryMonitoringMap[applicationId];
			}
		}
		return result;
	}

	public static bool AreDiagnosticCountersEnabled(Guid applicationId)
	{
		bool value = false;
		if (persistDiagnosticsCountersMap.TryGetValue(applicationId, out value))
		{
			return value;
		}
		return false;
	}

	public static bool IsVerboseSubFlowTimingEnabled(Guid applicationId)
	{
		bool result = false;
		lock (verboseSubFlowTimingMapLock)
		{
			if (verboseSubFlowTimingMap.ContainsKey(applicationId))
			{
				result = verboseSubFlowTimingMap[applicationId];
			}
		}
		return result;
	}

	internal static void ProvisionJob(SearchService searchService)
	{
		TraceDiagnosticsProvider jobDefinition = GetJobDefinition(searchService);
		if (jobDefinition == null)
		{
			ULS.SendTraceTag(1684830009u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Ensuring that an SPUsageApplication exists for TraceDiagnosticsProvider and Health Monitoring.");
			SPUsageService.EnsureApplication();
			jobDefinition = new TraceDiagnosticsProvider(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TraceDiagnosticsProviderJob_Title), JobName, "every 1 minutes between 0 and 59", searchService);
			jobDefinition.Update(ensure: true);
			Microsoft.Office.Server.Search.Monitoring.HealthStatUpdateJobDefinition.ProvisionJob(searchService);
		}
	}

	internal static void UnprovisionJob(SearchService searchService)
	{
		TraceDiagnosticsProvider jobDefinition = GetJobDefinition(searchService);
		if (jobDefinition != null)
		{
			jobDefinition.Delete();
		}
	}

	private static TraceDiagnosticsProvider GetJobDefinition(SearchService searchService)
	{
		return searchService.JobDefinitions.GetValue<TraceDiagnosticsProvider>(JobName);
	}

	public override void OnProvisioning()
	{
		base.OnProvisioning();
		ensureAggregatorsCreated();
		foreach (Microsoft.Office.Server.Search.Monitoring.ITraceAggregator aggregator in aggregators)
		{
			aggregator.ProvisionSchema(this);
		}
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetCrawlPipeline(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetCrawlProcessingPerActivity(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetCrawlProcessingPerComponent(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetCrawlLatency(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetRepositoryTimePerCrawl(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetHighPriorityTransactions(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetCrawlLoad(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetCrawlLatencySummary(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetCrawlQueue(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetCrawlRatePerContentSource(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetCrawlRatePerContentSourceSummary(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetCrawlRatePerType(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetCrawlRatePerTypeSummary(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetDocumentProcessingActivity(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetQueryLatency(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetQueryLatencyTrend(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetRecentStats(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetFederationQueryLatency(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetSubFlowQueryLatency(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetIndexEngineQueryLatency(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetCrawlFreshness(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetQueryTags(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetDictionaryMonitoringPerFlowData(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetDictionaryMonitoringLastRunData(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetCPUUsage(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetMemoryUsage(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetCPUMemoryCombinedUsage(this);
		Microsoft.Office.Server.Search.Monitoring.DataAccess.ProvisionGetCrawlFreshnessSummary(this);
	}

	private void ensureListening()
	{
		ensureAggregatorsCreated();
		lock (aggregators)
		{
			if (!isListening)
			{
				if (!ThreadPool.QueueUserWorkItem(delegate
				{
					try
					{
						using TraceEventSession traceEventSession = new TraceEventSession("OfficeSearchHealthSession", null);
						ETWTraceEventSource eTWTraceEventSource = new ETWTraceEventSource("OfficeSearchHealthSession", TraceEventSourceType.Session);
						traceEventSession.EnableProvider(SearchEtwProviderGuid, 0, TraceEventLevel.Verbose);
						traceEventSession.EnableProvider(SfSearchEtwProviderGuid, 0, TraceEventLevel.Verbose);
						MicrosoftSharePointProductsSharePointServerSearchTraceEventParser eventParser = new MicrosoftSharePointProductsSharePointServerSearchTraceEventParser(eTWTraceEventSource);
						MicrosoftOfficeServerSearchTraceEventParser eventParser2 = new MicrosoftOfficeServerSearchTraceEventParser(eTWTraceEventSource);
						foreach (Microsoft.Office.Server.Search.Monitoring.ITraceAggregator aggregator in aggregators)
						{
							if (aggregator != null)
							{
								if (SfAggregatorTypes.Contains(aggregator.GetType()))
								{
									aggregator.SetEventParser(eventParser2);
								}
								else
								{
									aggregator.SetEventParser(eventParser);
								}
							}
						}
						try
						{
							eTWTraceEventSource.Process();
						}
						finally
						{
							lock (aggregators)
							{
								isListening = false;
							}
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1684830256u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "An exception occurred on the TraceDiagnosticsProvider trace session listening thread: {0} {1}.", ex.Message, ex.StackTrace);
					}
				}))
				{
					throw new ApplicationException("Failed to start ETW listening thread");
				}
				isListening = true;
			}
		}
	}

	private void ensureAggregatorsCreated()
	{
		lock (aggregators)
		{
			if (!aggregatorsCreated)
			{
				List<Microsoft.Office.Server.Search.Monitoring.ITraceAggregator> list = new List<Microsoft.Office.Server.Search.Monitoring.ITraceAggregator>();
				Microsoft.Office.Server.Search.Monitoring.QueryTagTraceAggregator queryTagTraceAggregator = new Microsoft.Office.Server.Search.Monitoring.QueryTagTraceAggregator();
				list.Add(queryTagTraceAggregator);
				list.Add(new Microsoft.Office.Server.Search.Monitoring.UIQueryTraceAggregator());
				list.Add(new Microsoft.Office.Server.Search.Monitoring.UIQueryTraceAggregatorProxy(queryTagTraceAggregator));
				list.Add(new Microsoft.Office.Server.Search.Monitoring.WebPartQueryTraceAggregator());
				list.Add(new Microsoft.Office.Server.Search.Monitoring.WebPartQueryTraceAggregatorProxy());
				list.Add(new Microsoft.Office.Server.Search.Monitoring.OMQueryTraceAggregator());
				list.Add(new Microsoft.Office.Server.Search.Monitoring.OMQueryTraceAggregatorProxy(queryTagTraceAggregator));
				list.Add(new Microsoft.Office.Server.Search.Monitoring.QueryErrorTraceAggregator());
				list.Add(new Microsoft.Office.Server.Search.Monitoring.QueryErrorTraceAggregatorProxy());
				list.Add(new Microsoft.Office.Server.Search.Monitoring.CrawlDocumentStatsTraceAggregator());
				list.Add(new Microsoft.Office.Server.Search.Monitoring.CrawlProgressTraceAggregator());
				list.Add(new Microsoft.Office.Server.Search.Monitoring.CrawlerHitTraceAggregator());
				list.Add(new Microsoft.Office.Server.Search.Monitoring.FlowTraceAggregator(queryTagTraceAggregator));
				list.Add(new Microsoft.Office.Server.Search.Monitoring.IndexLookupQueryTraceAggregator(queryTagTraceAggregator));
				list.Add(new Microsoft.Office.Server.Search.Monitoring.IndexEngineQueryTraceAggregator(queryTagTraceAggregator));
				list.Add(new Microsoft.Office.Server.Search.Monitoring.CrawlCurrentLoadTraceAggregator());
				list.Add(new Microsoft.Office.Server.Search.Monitoring.SubFlowTraceAggregator(queryTagTraceAggregator));
				list.Add(new Microsoft.Office.Server.Search.Monitoring.FeedRateTraceAggregator());
				list.Add(new Microsoft.Office.Server.Search.Monitoring.DiagnosticsCounterTraceAggregator());
				list.Add(new Microsoft.Office.Server.Search.Monitoring.DictionaryDeploymentEventAggregator());
				list.Add(new Microsoft.Office.Server.Search.Monitoring.WordBreakerMonitoringEventAggregator());
				list.Add(new Microsoft.Office.Server.Search.Monitoring.SystemMetricsTraceAggregator());
				aggregators = list;
				aggregatorsCreated = true;
			}
		}
	}

	internal static IEnumerable<SearchServiceApplication> getActiveSearchServiceApplications()
	{
		SearchService searchService = SearchService.GetService(SPFarm.Local);
		if (searchService == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchService));
		}
		foreach (SPServiceApplication app in searchService.SearchApplications)
		{
			SearchServiceApplication searchApp = app as SearchServiceApplication;
			if (!(searchApp == null))
			{
				yield return searchApp;
			}
		}
	}

	internal static IEnumerable<SearchServiceApplicationProxy> getSearchServiceApplicationProxies()
	{
		SPFarm farm = SPFarm.Local;
		if (!(farm != null))
		{
			yield break;
		}
		SearchQueryAndSiteSettingsServiceProxy webServiceProxy = farm.ServiceProxies.GetValue<SearchQueryAndSiteSettingsServiceProxy>();
		if (!(webServiceProxy != null))
		{
			yield break;
		}
		foreach (SPServiceApplicationProxy appProxy in webServiceProxy.ApplicationProxies)
		{
			yield return appProxy as SearchServiceApplicationProxy;
		}
	}
}
