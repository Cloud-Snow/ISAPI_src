using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using System.Threading;
using Microsoft.Ceres.AnalysisEngine.Shared;
using Microsoft.Ceres.AnalysisEngine.Shared.Services;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.SearchCore.TenantMapping;
using Microsoft.Ceres.UsageAnalytics.Analysis;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.TenantMapping;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

[Guid("9DAEBBD0-F8A9-4746-BB26-ACEB3DAF4EF2")]
public sealed class UsageAnalyticsJobDefinition : SPJobDefinition
{
	internal enum JobPollingMode
	{
		Normal = 1,
		Failure,
		Overdue,
		Reprocess
	}

	private const string JobScheduleString = "every 10 minutes";

	private const string UsageAnalytics = "UsageAnalytics";

	internal const string AnalysisName = "UsageAnalytics";

	private const int NONE = 0;

	private const int STOPPED = 1;

	private const int FAILED = 2;

	private const int RETRYCONST = 3;

	[Persisted]
	private Guid ssaId;

	[Persisted]
	private string ssaDisplayName;

	[Persisted]
	private int _numFailed;

	[Persisted]
	private int _numOverdue;

	[Persisted]
	private int _numNoSearchApplication;

	[Persisted]
	private int _numNoAnalysisEngine;

	[Persisted]
	private int _numNoEventStore;

	[Persisted]
	private int _numNoEventConfig;

	[Persisted]
	private int _numNoPurgeScopes;

	[Persisted]
	private JobPollingMode _pollingMode = JobPollingMode.Normal;

	[Persisted]
	private DateTime _nextAnalysisRun = new DateTime(0L);

	[Persisted]
	private int _hourOfNextRun = 1;

	[Persisted]
	private DateTime _lastAnalysisStartTime = new DateTime(0L);

	[Persisted]
	private DateTime _lastAnalysisCompleteTime = DateTime.Now;

	[Persisted]
	private bool _refeedToIndexOnNextRun;

	[Persisted]
	private string _customEventLocation;

	[Persisted]
	private int _oldAnalysisState;

	[Persisted]
	private int _utcDayOffset;

	[Persisted]
	private int _retryFactor = 1;

	[Persisted]
	private DateTime _nextRetryRun;

	[Persisted]
	private int _processedDaysCount;

	[Persisted]
	private int _updateRelationShipCacheThreshold = 7;

	[Persisted]
	private bool _analysisStarted;

	private TimeSpan _maxAverageProcessingTimeFor2Days = TimeSpan.FromHours(9.0);

	private TimeSpan _maxAverageProcessingTimeFor3Days = TimeSpan.FromHours(6.0);

	private DateTime _now;

	private string _uaTimerJobId;

	private readonly int MaxFailed = 5;

	private readonly int MaxOverdue = 3;

	private readonly int MaxNoSearchApplication = 3;

	private readonly int MaxNoAnalysisEngine = 3;

	private readonly int MaxNoEventStore = 3;

	private readonly int MaxNoEventConfig = 3;

	private SearchServiceApplication _searchApp;

	private IAnalysisEngineAgent _analysisEngine;

	private SystemClient _systemClient;

	private AnalysisInfo _analysisInfo;

	private AnalyticsTenantConfigCollection _tenantConfig;

	private bool isDirty;

	public override string DisplayName => string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.Search_UsageAnalytics_TimerJobName, CultureInfo.CurrentCulture), new object[1] { ssaDisplayName });

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.Search_UsageAnalytics_TimerJobDesc, CultureInfo.CurrentCulture);

	private string UATimerJobId
	{
		get
		{
			if (_uaTimerJobId == null)
			{
				_uaTimerJobId = string.Format(CultureInfo.InvariantCulture, "UsageAnalyticsTimerJob-{0}", new object[1] { ssaId });
			}
			return _uaTimerJobId;
		}
	}

	private static DateTime Now => DateTime.Now;

	private int NumFailed
	{
		get
		{
			return _numFailed;
		}
		set
		{
			SetValue(ref _numFailed, value);
		}
	}

	private int NumOverdue
	{
		get
		{
			return _numOverdue;
		}
		set
		{
			SetValue(ref _numOverdue, value);
		}
	}

	private int NumNoSearchApplication
	{
		get
		{
			return _numNoSearchApplication;
		}
		set
		{
			SetValue(ref _numNoSearchApplication, value);
		}
	}

	private int NumNoAnalysisEngine
	{
		get
		{
			return _numNoAnalysisEngine;
		}
		set
		{
			SetValue(ref _numNoAnalysisEngine, value);
		}
	}

	private int NumNoEventStore
	{
		get
		{
			return _numNoEventStore;
		}
		set
		{
			SetValue(ref _numNoEventStore, value);
		}
	}

	private int NumNoEventConfig
	{
		get
		{
			return _numNoEventConfig;
		}
		set
		{
			SetValue(ref _numNoEventConfig, value);
		}
	}

	private int NumNoPurgeScopes
	{
		get
		{
			return _numNoPurgeScopes;
		}
		set
		{
			SetValue(ref _numNoPurgeScopes, value);
		}
	}

	private JobPollingMode PollingMode
	{
		get
		{
			return _pollingMode;
		}
		set
		{
			SetValue(ref _pollingMode, value);
		}
	}

	private DateTime NextAnalysisRun
	{
		get
		{
			return _nextAnalysisRun;
		}
		set
		{
			SetValue(ref _nextAnalysisRun, value);
		}
	}

	private int HourOfNextRun
	{
		get
		{
			int num = _hourOfNextRun;
			if (DateTime.Now.Date.AddHours(num).ToUniversalTime().Hour == 0)
			{
				ULS.SendTraceTag(3220356u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "Scheduled analysis start hour will be postponed 1h.");
				num++;
			}
			return num;
		}
		set
		{
			SetValue(ref _hourOfNextRun, value);
		}
	}

	private DateTime LastAnalysisStartTime
	{
		get
		{
			return _lastAnalysisStartTime;
		}
		set
		{
			SetValue(ref _lastAnalysisStartTime, value);
		}
	}

	private DateTime LastAnalysisCompleteTime
	{
		get
		{
			return _lastAnalysisCompleteTime;
		}
		set
		{
			SetValue(ref _lastAnalysisCompleteTime, value);
		}
	}

	private bool RefeedToIndexOnNextRun
	{
		get
		{
			return _refeedToIndexOnNextRun;
		}
		set
		{
			SetValue(ref _refeedToIndexOnNextRun, value);
		}
	}

	private bool AnalysisStarted
	{
		get
		{
			return _analysisStarted;
		}
		set
		{
			SetValue(ref _analysisStarted, value);
		}
	}

	private string CustomEventLocation
	{
		get
		{
			return _customEventLocation;
		}
		set
		{
			SetValue(ref _customEventLocation, value);
		}
	}

	private int OldAnalysisState
	{
		get
		{
			return _oldAnalysisState;
		}
		set
		{
			SetValue(ref _oldAnalysisState, value);
		}
	}

	private int DayOffset
	{
		get
		{
			return 0;
		}
		set
		{
			SetValue(ref _utcDayOffset, 0);
		}
	}

	private int RetryFactor
	{
		get
		{
			return _retryFactor;
		}
		set
		{
			SetValue(ref _retryFactor, value);
		}
	}

	private DateTime NextRetryRun
	{
		get
		{
			return _nextRetryRun;
		}
		set
		{
			SetValue(ref _nextRetryRun, value);
			ULS.SendTraceTag(1906881u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "Scheduled next potential retry on failure to {0}", _nextRetryRun);
		}
	}

	private int ProcessedDaysCount
	{
		get
		{
			return _processedDaysCount;
		}
		set
		{
			SetValue(ref _processedDaysCount, value);
		}
	}

	public int UpdateRelationShipCacheThreshold
	{
		get
		{
			return _updateRelationShipCacheThreshold;
		}
		set
		{
			SetValue(ref _updateRelationShipCacheThreshold, value);
			ULS.SendTraceTag(1906882u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "Set UpdateRelationShipCacheThreshold to {0}", _updateRelationShipCacheThreshold);
		}
	}

	public bool RecommendationsSecurityTrimmingEnabled
	{
		get
		{
			RecommendationsProperties recommendationsProperties = new RecommendationsProperties(GetSearchServiceApplication());
			if (recommendationsProperties.FailedToRetrieve)
			{
				throw new UsageAnalyticsJobException(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.Search_UsageAnalytics_RecommendationsFailedToRetrieveProperties, CultureInfo.CurrentCulture));
			}
			return recommendationsProperties.SecurityTrimmingEnabled;
		}
		set
		{
			RecommendationsProperties recommendationsProperties = new RecommendationsProperties(GetSearchServiceApplication());
			if (recommendationsProperties.FailedToRetrieve)
			{
				throw new UsageAnalyticsJobException(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.Search_UsageAnalytics_RecommendationsFailedToRetrieveProperties, CultureInfo.CurrentCulture));
			}
			if (recommendationsProperties.SecurityTrimmingEnabled != value)
			{
				recommendationsProperties.SecurityTrimmingEnabled = value;
				recommendationsProperties.UpdateProperties(throwOnError: true, persistToDb: true);
			}
		}
	}

	public UsageAnalyticsJobDefinition()
	{
	}

	internal UsageAnalyticsJobDefinition(SearchServiceApplication ssa)
		: base(GetName(ssa.Id), SearchService.Service, GetServer(ssa), SPJobLockType.Job)
	{
		if (ssa == null)
		{
			throw new ArgumentNullException("ssa");
		}
		ssaId = ssa.Id;
		ssaDisplayName = ssa.DisplayName;
	}

	internal static string GetName(Guid ssaId)
	{
		return string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.Search_UsageAnalytics_TimerJobName), new object[1] { ssaId.ToString() });
	}

	private SearchServiceApplication GetSearchServiceApplication()
	{
		SearchServiceApplication searchServiceApplication = base.Farm.GetObject(ssaId) as SearchServiceApplication;
		if (searchServiceApplication == null)
		{
			NumNoSearchApplication++;
			ULS.SendMappedEventTag(1406348u, ULSEvent.eventSearch_UsageAnalyticsSSANotAvailable, UATimerJobId);
			ULS.SendTraceTag(1364096u, ULSCat.msoulscat_SEARCH_UsageAnalytics, (NumNoSearchApplication >= MaxNoSearchApplication) ? ULSTraceLevel.Monitorable : ULSTraceLevel.High, "Unable to get Search Application with id {0}. Skipping analysis.", ssaId);
			throw new ServiceNotFoundException("Failed to locate Search Service Application");
		}
		NumNoSearchApplication = 0;
		return searchServiceApplication;
	}

	internal void ResetState()
	{
		ULS.SendTraceTag(1364097u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Verbose, "Resetting timer job state");
		int num = (NumNoEventConfig = 0);
		int num3 = (NumNoEventStore = num);
		int num5 = (NumNoAnalysisEngine = num3);
		int num7 = (NumNoSearchApplication = num5);
		int numFailed = (NumOverdue = num7);
		NumFailed = numFailed;
		LastAnalysisStartTime = new DateTime(0L);
		LastAnalysisCompleteTime = new DateTime(0L);
		NextAnalysisRun = new DateTime(0L);
		OldAnalysisState = 0;
		SetPollingMode(JobPollingMode.Normal);
	}

	internal void SetNextAnalysisRun(DateTime when)
	{
		ULS.SendTraceTag(1406349u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Verbose, "Setting NextAnalysisRun to {0}", when);
		NextAnalysisRun = when;
		Update();
	}

	public void SetDailyAnalysisScheduleHour(int newHour)
	{
		if (newHour < 0 || newHour > 23)
		{
			string text = newHour + " is outside valid range. Hour parameter must be in the range 0 - 23.";
			ULS.SendTraceTag(1364099u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Verbose, text);
			throw new ArgumentException(text);
		}
		HourOfNextRun = newHour;
		try
		{
			_searchApp = GetSearchServiceApplication();
			if (_analysisEngine == null && !GetAnalysisEngine())
			{
				NextAnalysisRun = new DateTime(NextAnalysisRun.Year, NextAnalysisRun.Month, NextAnalysisRun.Day, HourOfNextRun, 0, 0);
			}
			else
			{
				_now = Now;
				HandleInitialTimerjobRun();
			}
		}
		finally
		{
			DisposeSystemClient();
			Update();
		}
		ULS.SendTraceTag(1364100u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Updating execution time for UsageAnalytics. Next run is set to {0}", NextAnalysisRun);
	}

	public void SetDayOffset(int offset)
	{
		if (offset < -23 || offset > 23)
		{
			throw new ArgumentException("Offset must be between -23 and 23");
		}
		ULS.SendTraceTag(1877892u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Updating DayOffset. Old value {0}. New value {1}", DayOffset, offset);
		DayOffset = offset;
		Update();
	}

	public void SetRefeedToSearchIndexOnNextRun()
	{
		ULS.SendTraceTag(1364101u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Setting flag to indicate that the UA parameter RefeedFromCache will be set to true before next UsageAnalysis run.");
		RefeedToIndexOnNextRun = true;
		Update();
	}

	public void StopAnalysis()
	{
		CheckTimerjobDisabled();
		using SystemClient systemClient = GetSearchServiceApplication().GetSystemClient();
		IAnalysisEngineAgent analysisEngine = GetAnalysisEngine(systemClient);
		AnalysisInfo analysis = analysisEngine.GetAnalysis("UsageAnalytics");
		if (analysis.State != AnalysisState.Stopped && analysis.State != AnalysisState.Stopping)
		{
			analysisEngine.StopAnalysis("UsageAnalytics");
		}
	}

	public void StartAnalysis()
	{
		CheckTimerjobDisabled();
		using SystemClient systemClient = GetSearchServiceApplication().GetSystemClient();
		IAnalysisEngineAgent analysisEngine = GetAnalysisEngine(systemClient);
		AnalysisInfo analysis = analysisEngine.GetAnalysis("UsageAnalytics");
		if (analysis.State != AnalysisState.Stopped && analysis.State != AnalysisState.Failed)
		{
			string message = string.Format(CultureInfo.InvariantCulture, "Analysis start require state to be stopped or failed. Current state: {0}", new object[1] { analysis.State });
			throw new InvalidOperationException(message);
		}
		NextAnalysisRun = Now.AddDays(-1.0);
		try
		{
			ExecuteUsageAnalytics();
		}
		finally
		{
			DisposeSystemClient();
		}
	}

	public string StartAnalysis(string directory)
	{
		if (string.IsNullOrEmpty(directory))
		{
			throw new ArgumentNullException("directory");
		}
		if (!directory.StartsWith("\\\\", StringComparison.Ordinal))
		{
			throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.Search_UsageAnalytics_StartAnalysis_UNCException, CultureInfo.CurrentCulture));
		}
		if (!System.IO.Directory.Exists(directory))
		{
			throw new DirectoryNotFoundException(directory);
		}
		CustomEventLocation = directory;
		string result = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.Search_UsageAnalytics_StartAnalysis_Postponed, CultureInfo.CurrentCulture), new object[1] { base.Schedule });
		try
		{
			CheckTimerjobDisabled();
		}
		catch (InvalidOperationException)
		{
			SaveStateIfChanged();
			ULS.SendTraceTag(1906765u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "The timer job was not disabled, postponed custom processing run");
			return result;
		}
		using (SystemClient systemClient = GetSearchServiceApplication().GetSystemClient())
		{
			IAnalysisEngineAgent analysisEngine = GetAnalysisEngine(systemClient);
			AnalysisInfo analysis = analysisEngine.GetAnalysis("UsageAnalytics");
			if (analysis.State != AnalysisState.Stopped && analysis.State != AnalysisState.Failed)
			{
				SaveStateIfChanged();
				ULS.SendTraceTag(2762054u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "Analysis was still active ({0}), postponed custom processing run", analysis.State);
				return result;
			}
			try
			{
				ExecuteUsageAnalytics();
			}
			finally
			{
				DisposeSystemClient();
				CustomEventLocation = null;
				SaveStateIfChanged();
			}
		}
		return Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.Search_UsageAnalytics_StartAnalysis_ProcessingInitiated, CultureInfo.CurrentCulture);
	}

	public void ResumeAnalysis()
	{
		CheckTimerjobDisabled();
		using SystemClient systemClient = GetSearchServiceApplication().GetSystemClient();
		IAnalysisEngineAgent analysisEngine = GetAnalysisEngine(systemClient);
		AnalysisInfo analysis = analysisEngine.GetAnalysis("UsageAnalytics");
		if (analysis.State != AnalysisState.Paused)
		{
			string message = string.Format(CultureInfo.InvariantCulture, "Analysis resume require state to be paused. Current state: {0}", new object[1] { analysis.State });
			throw new InvalidOperationException(message);
		}
		analysisEngine.StartAnalysis("UsageAnalytics");
		AnalysisStarted = true;
	}

	public void SuspendAnalysis()
	{
		CheckTimerjobDisabled();
		using SystemClient systemClient = GetSearchServiceApplication().GetSystemClient();
		IAnalysisEngineAgent analysisEngine = GetAnalysisEngine(systemClient);
		AnalysisInfo analysis = analysisEngine.GetAnalysis("UsageAnalytics");
		if (analysis.State != AnalysisState.Running)
		{
			string message = string.Format(CultureInfo.InvariantCulture, "Analysis not in state running. Current state: {0}", new object[1] { analysis.State });
			throw new InvalidOperationException(message);
		}
		analysisEngine.SuspendAnalysis("UsageAnalytics");
	}

	public void ClearAnalysis()
	{
		CheckTimerjobDisabled();
		using SystemClient systemClient = GetSearchServiceApplication().GetSystemClient();
		IAnalysisEngineAgent analysisEngine = GetAnalysisEngine(systemClient);
		AnalysisInfo analysis = analysisEngine.GetAnalysis("UsageAnalytics");
		if (analysis.State != AnalysisState.Stopped && analysis.State != AnalysisState.Failed)
		{
			string message = string.Format(CultureInfo.InvariantCulture, "Analysis needs to be in state stopped or failed to clear cache. Current state: {0}", new object[1] { analysis.State });
			throw new InvalidOperationException(message);
		}
		analysisEngine.ClearAnalysis("UsageAnalytics");
	}

	public AnalysisInfo GetAnalysisInfo()
	{
		using SystemClient systemClient = GetSearchServiceApplication().GetSystemClient();
		return GetAnalysisEngine(systemClient).GetAnalysis("UsageAnalytics");
	}

	public Dictionary<string, string> GetAnalysisConfiguration()
	{
		using SystemClient systemClient = GetSearchServiceApplication().GetSystemClient();
		return GetAnalysisEngine(systemClient).GetAnalysisConfiguration("UsageAnalytics");
	}

	public void RefreshAnalysisConfiguration()
	{
		using SystemClient systemClient = GetSearchServiceApplication().GetSystemClient();
		GetAnalysisEngine(systemClient).RefreshAnalysisConfiguration("UsageAnalytics");
	}

	internal void SetAnalysisConfiguration(Dictionary<string, string> configuration)
	{
		using SystemClient systemClient = GetSearchServiceApplication().GetSystemClient();
		GetAnalysisEngine(systemClient).SetAnalysisConfiguration("UsageAnalytics", configuration);
	}

	private static IAnalysisEngineAgent GetAnalysisEngine(SystemClient systemClient)
	{
		IAnalysisEngineAgent managementAgentClient = systemClient.GetManagementAgentClient<IAnalysisEngineAgent>(systemClient.NodeName, "AnalysisEngineComponent");
		if (managementAgentClient == null)
		{
			throw new ServiceNotFoundException("Failed to connect to Analysis Engine");
		}
		return managementAgentClient;
	}

	private bool IsTimerjobCurrentlyRunning()
	{
		SPServiceCollection services = SPFarm.Local.Services;
		foreach (SPService item in services)
		{
			SPRunningJobCollection runningJobs = item.RunningJobs;
			foreach (SPRunningJob item2 in runningJobs)
			{
				if (item2.JobDefinitionId.CompareTo(base.Id) == 0)
				{
					return true;
				}
			}
		}
		return false;
	}

	private void CheckTimerjobDisabled()
	{
		if (!base.IsDisabled)
		{
			string message = string.Format(CultureInfo.InvariantCulture, "This timerjob command require that the timerjob schedule is disabled. Do run tj.DisableTimerjobSchedule() and when finished using the commands do run tj.EnableTimerjobSchedule()");
			throw new InvalidOperationException(message);
		}
		if (IsTimerjobCurrentlyRunning())
		{
			string message2 = string.Format(CultureInfo.InvariantCulture, "Command could not be executed since timerjob is currently running. Try command again.");
			throw new InvalidOperationException(message2);
		}
	}

	public void DisableTimerjobSchedule()
	{
		base.IsDisabled = true;
		Update();
	}

	public void EnableTimerjobSchedule()
	{
		base.IsDisabled = false;
		Update();
	}

	private void DisposeSystemClient()
	{
		if (_systemClient != null)
		{
			_systemClient.Dispose();
			_systemClient = null;
		}
	}

	private bool GetAnalysisEngine()
	{
		try
		{
			_systemClient = _searchApp.GetSystemClient();
			_analysisEngine = _systemClient.GetManagementAgentClient<IAnalysisEngineAgent>(_systemClient.NodeName, "AnalysisEngineComponent");
			if (_analysisEngine == null)
			{
				_systemClient.Dispose();
				_systemClient = null;
				throw new UsageAnalyticsJobException("Failed to connect to Analysis Engine");
			}
		}
		catch (Exception ex)
		{
			NumNoAnalysisEngine++;
			ULS.SendMappedEventTag(1406352u, ULSEvent.eventSearch_UsageAnalyticsAPENotAvailable, UATimerJobId);
			ULS.SendTraceTag(1364102u, ULSCat.msoulscat_SEARCH_UsageAnalytics, (NumNoAnalysisEngine >= MaxNoAnalysisEngine) ? ULSTraceLevel.Monitorable : ULSTraceLevel.High, "Unable to get Analysis Engine: {0}. Skipping analysis.", ex);
			return false;
		}
		NumNoAnalysisEngine = 0;
		return true;
	}

	private bool GetEventTypeConfiguration()
	{
		try
		{
			_tenantConfig = AnalyticsTenantConfigCollection.GetLocal(_searchApp);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1906850u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Monitorable, "Unable to instantiate AnalyticsTenantConfigCollection(): {0}", ex);
			_tenantConfig = null;
		}
		if (_tenantConfig == null)
		{
			NumNoEventConfig++;
			ULS.SendMappedEventTag(1406353u, ULSEvent.eventSearch_UsageAnalyticsEventConfigNotAvailable, UATimerJobId);
			if (LastAnalysisStartTime.Ticks == 0)
			{
				ULS.SendTraceTag(1364103u, ULSCat.msoulscat_SEARCH_UsageAnalytics, (NumNoEventConfig >= MaxNoEventConfig) ? ULSTraceLevel.Monitorable : ULSTraceLevel.High, "Unable to get event configuration. Skipping analysis.");
				return false;
			}
			ULS.SendTraceTag(1364104u, ULSCat.msoulscat_SEARCH_UsageAnalytics, (NumNoEventConfig >= MaxNoEventConfig) ? ULSTraceLevel.High : ULSTraceLevel.Medium, "Unable to get event configuration, using old configuration.");
		}
		else
		{
			NumNoEventConfig = 0;
		}
		return true;
	}

	private bool CheckEventStore()
	{
		try
		{
			AnalyticsEventStore analyticsEventStore = new AnalyticsEventStore(_searchApp);
			analyticsEventStore.GetFileList(_now, _now);
		}
		catch (Exception ex)
		{
			NumNoEventStore++;
			ULS.SendMappedEventTag(1406354u, ULSEvent.eventSearch_UsageAnalyticsEventStoreNotAvailable, UATimerJobId);
			ULS.SendTraceTag(1364105u, ULSCat.msoulscat_SEARCH_UsageAnalytics, (NumNoEventStore >= MaxNoEventStore) ? ULSTraceLevel.Monitorable : ULSTraceLevel.High, "Unable to get event store: {0}. Skipping analysis.", ex);
			return false;
		}
		NumNoEventStore = 0;
		return true;
	}

	private void SetPollingMode(JobPollingMode mode)
	{
		ULS.SendTraceTag(1364107u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "Switching polling mode from {0} to {1}", PollingMode, mode);
		PollingMode = mode;
	}

	private void HandleUpdateRelationShipCache(Dictionary<string, string> config, bool isCustomProcessing)
	{
		AnalysisState analysisState = _analysisInfo.State;
		if (OldAnalysisState != 0)
		{
			analysisState = ((OldAnalysisState != 1) ? AnalysisState.Failed : AnalysisState.Stopped);
		}
		if (PollingMode == JobPollingMode.Normal && analysisState != AnalysisState.Failed)
		{
			ProcessedDaysCount++;
			ULS.SendTraceTag(1906851u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "Processed days count increased to {0}", ProcessedDaysCount);
		}
		config[UsageAnalyticsConstants.UaUpdateRelationshipCache] = bool.FalseString;
		if (!isCustomProcessing && ProcessedDaysCount >= UpdateRelationShipCacheThreshold)
		{
			ULS.SendTraceTag(1364109u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "Force update of relationship cache and clear event cache.");
			config[UsageAnalyticsConstants.UaUpdateRelationshipCache] = bool.TrueString;
			ProcessedDaysCount = 0;
		}
	}

	private bool HandleInitialTimerjobRun()
	{
		bool flag = false;
		Dictionary<string, string> analysisConfiguration = _analysisEngine.GetAnalysisConfiguration("UsageAnalytics");
		string text = (analysisConfiguration.ContainsKey(UsageAnalyticsConstants.UaProcessingDate) ? analysisConfiguration[UsageAnalyticsConstants.UaProcessingDate] : string.Empty);
		if (!string.IsNullOrEmpty(text))
		{
			DateTime dateTime = ParseTime(text);
			if (_analysisInfo != null && _analysisInfo.LastRunCompletedTime < dateTime)
			{
				ULS.SendTraceTag(6330327u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "LastRunCompletedTime {0} < last processing date {1}, meaning that the analysis has been paused without completing. Forcing run of analysis now", _analysisInfo.LastRunCompletedTime, dateTime);
				flag = true;
			}
			else
			{
				ULS.SendTraceTag(5251653u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Initial timer job run with previously run analysis (COU). Checking if we should run now.");
				DateTime start = DateTime.UtcNow.Date.AddDays(-1.0);
				SetDateConfig(analysisConfiguration, start);
				string text2 = analysisConfiguration[UsageAnalyticsConstants.UaProcessingDate];
				if (text2 != text)
				{
					ULS.SendTraceTag(5251654u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Last processing date {0} != new processing date {1}. Forcing scheduling of analysis now", text, text2);
					flag = true;
				}
				else
				{
					ULS.SendTraceTag(5251655u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Running now would process the same day, not scheduling immediately.");
				}
			}
		}
		if (flag)
		{
			NextAnalysisRun = _now;
		}
		else if (_now.Hour >= HourOfNextRun)
		{
			NextAnalysisRun = new DateTime(_now.Year, _now.Month, _now.Day, HourOfNextRun, 0, 0).AddDays(1.0);
		}
		else
		{
			NextAnalysisRun = new DateTime(_now.Year, _now.Month, _now.Day, HourOfNextRun, 0, 0);
		}
		return flag;
	}

	private DateTime ParseTime(string inputDate)
	{
		if (!DateTime.TryParseExact(inputDate, UsageAnalyticsConstants.UaDateFormat, UsageAnalyticsConstants.UaCultureInfo, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var result) && !DateTime.TryParseExact(inputDate, UsageAnalyticsConstants.UaDateFormatWithSeconds, UsageAnalyticsConstants.UaCultureInfo, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out result))
		{
			throw new Exception(string.Format(CultureInfo.InvariantCulture, "Processing time is not on the expected format: {0}.", new object[1] { UsageAnalyticsConstants.UaDateFormat }));
		}
		return result;
	}

	private bool TimeToRunAnalysis()
	{
		if (NextAnalysisRun.Ticks == 0)
		{
			bool result = HandleInitialTimerjobRun();
			ULS.SendTraceTag(1607119u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "First UA timerjob run. Setting first analysis run time to : {0}", NextAnalysisRun);
			return result;
		}
		if (NextAnalysisRun.CompareTo(_now) <= 0)
		{
			return true;
		}
		return false;
	}

	private bool ValidateLastLinksStoreInputRun(Dictionary<string, string> config)
	{
		int num = 10;
		if (config.TryGetValue(UsageAnalyticsConstants.UaDeleteThreshold, out var value) && int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var result))
		{
			num = result;
		}
		AnalysisInfo analysis = _analysisEngine.GetAnalysis("LinksStoreInput");
		if (analysis != null && analysis.LastRunCompletedTime.HasValue)
		{
			DateTime value2 = analysis.LastRunCompletedTime.Value;
			TimeSpan timeSpan = _now - value2;
			if (timeSpan >= TimeSpan.FromDays(num))
			{
				ULS.SendMappedEventTag(1663905u, ULSEvent.eventSearch_UsageAnalyticsLinkAnalysisTooOld, UATimerJobId, timeSpan.Days.ToString(CultureInfo.InvariantCulture), value2.ToString(CultureInfo.InvariantCulture));
				ULS.SendMappedEventTag(1663906u, ULSEvent.eventSearch_UsageAnalyticsAnalysisFailedToStart, UATimerJobId);
				ULS.SendTraceTag(1663907u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Monitorable, "Last successful LinksStoreInput analysis was run : {0}. This is more than {1} days, so we cannot run analysis", value2, num);
				return false;
			}
		}
		return true;
	}

	private void SetDateConfig(Dictionary<string, string> config, DateTime start)
	{
		string uaDateFormat = UsageAnalyticsConstants.UaDateFormat;
		CultureInfo uaCultureInfo = UsageAnalyticsConstants.UaCultureInfo;
		start = start.AddHours(-DayOffset);
		config[UsageAnalyticsConstants.UaAnalysisStartDate] = start.ToString(uaDateFormat, uaCultureInfo);
		config[UsageAnalyticsConstants.UaAnalysisEndDate] = start.AddDays(1.0).AddHours(-1.0).ToString(uaDateFormat, uaCultureInfo);
		config[UsageAnalyticsConstants.UaProcessingDate] = config[UsageAnalyticsConstants.UaAnalysisEndDate];
	}

	private void SetCustomProcessingDate(Dictionary<string, string> config, DateTime start)
	{
		DateTime dateTime;
		try
		{
			string value = null;
			config.TryGetValue(UsageAnalyticsConstants.UaProcessingDate, out value);
			if (string.IsNullOrEmpty(value))
			{
				throw new ConfigException();
			}
			dateTime = UsageAnalyticsConfig.GetDateTimeValue(UsageAnalyticsConstants.UaProcessingDate, config).AddSeconds(1.0);
		}
		catch (ConfigException)
		{
			dateTime = start.AddHours(DayOffset).AddHours(-2.0);
		}
		config[UsageAnalyticsConstants.UaProcessingDate] = dateTime.ToString(UsageAnalyticsConstants.UaDateFormatWithSeconds, UsageAnalyticsConstants.UaCultureInfo);
	}

	private bool RunStartAnalysis(bool useExistingDates = false)
	{
		Dictionary<string, string> dictionary = null;
		try
		{
			dictionary = _analysisEngine.GetAnalysisConfiguration("UsageAnalytics");
		}
		catch (Exception ex)
		{
			ULS.SendMappedEventTag(1663903u, ULSEvent.eventSearch_UsageAnalyticsAnalysisConfigFailed, UATimerJobId);
			ULS.SendTraceTag(1663904u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Monitorable, string.Format(CultureInfo.InvariantCulture, "Unable to get Analysis Configuration: {0}.", new object[1] { ex.Message }));
			throw;
		}
		if (_tenantConfig != null)
		{
			Dictionary<Guid, Dictionary<long, EventType>> obj = ConvertEventTypeConfig();
			dictionary[UsageAnalyticsConstants.UaEventTypeConfiguration] = UsageAnalyticsConfig.SerializeToBase64(obj);
		}
		dictionary[UsageAnalyticsConstants.UaEventStoreLocation] = string.Empty;
		bool flag = !string.IsNullOrEmpty(CustomEventLocation);
		TimeSpan timeSpan = _now.Subtract(LastAnalysisStartTime);
		if (timeSpan.Days > 2 && LastAnalysisStartTime.Ticks != 0)
		{
			ULS.SendTraceTag(1364108u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Analysis has not started in {0} days.", timeSpan.Days);
		}
		DateTime dateTime = (useExistingDates ? NextAnalysisRun : new DateTime(_now.Year, _now.Month, _now.Day, HourOfNextRun, 0, 0).AddDays(1.0));
		TimeSpan timeSpan2;
		if (_analysisInfo != null && _analysisInfo.LastRunCompletedDurationTime.HasValue)
		{
			timeSpan2 = _analysisInfo.LastRunCompletedDurationTime.Value;
		}
		else
		{
			timeSpan2 = _maxAverageProcessingTimeFor2Days;
			ULS.SendTraceTag(1607120u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Monitorable, "Unable to determine runtime of last Usage Analytics analysis. This is expected behaviour if UA has never run. Setting UA runtime to {0}.", timeSpan2);
		}
		if (!flag && !ValidateLastLinksStoreInputRun(dictionary))
		{
			return false;
		}
		DateTime date = DateTime.UtcNow.Date;
		bool flag2 = false;
		int num = 0;
		if (!flag && (timeSpan.Days == 2 || timeSpan.Days == 3))
		{
			TimeSpan timeSpan3 = ((timeSpan.Days == 2) ? _maxAverageProcessingTimeFor2Days : _maxAverageProcessingTimeFor3Days);
			if (timeSpan2 < timeSpan3)
			{
				ULS.SendTraceTag(1406356u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "Reprocessing mode for {0} days reprocess entered.", timeSpan.Days);
				PollingMode = JobPollingMode.Reprocess;
				SetDateConfig(dictionary, date.AddDays(-timeSpan.Days));
				flag2 = true;
				num = timeSpan.Days - 1;
			}
			else
			{
				ULS.SendTraceTag(1406357u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Runtime for previous successful analysis {0}. This is more than the limit of {1}, so we proceed as normal with data from yesterday. Events two days back are skipped.", timeSpan2, timeSpan3);
				SetDateConfig(dictionary, date.AddDays(-1.0));
			}
		}
		else if (flag)
		{
			SetCustomProcessingDate(dictionary, date.AddDays(-1.0));
			dictionary[UsageAnalyticsConstants.UaEventStoreLocation] = CustomEventLocation;
			CustomEventLocation = null;
		}
		else if (!useExistingDates)
		{
			SetDateConfig(dictionary, date.AddDays(-1.0));
		}
		dictionary[UsageAnalyticsConstants.UaRefeedFromCache] = bool.FalseString;
		if (RefeedToIndexOnNextRun)
		{
			dictionary[UsageAnalyticsConstants.UaRefeedFromCache] = bool.TrueString;
			RefeedToIndexOnNextRun = false;
		}
		HandleDeleteConfig(dictionary);
		HandleUpdateRelationShipCache(dictionary, flag);
		HandlePendingTenantRefeed(dictionary);
		HandleTenantMoveImportRename(dictionary);
		dictionary[UsageAnalyticsConstants.UaTimerJobServer] = string.Format(CultureInfo.InvariantCulture, "{0}", new object[1] { (base.Server == null) ? "N/A" : base.Server.Address });
		dictionary[UsageAnalyticsConstants.UaDayOffset] = DayOffset.ToString(CultureInfo.InvariantCulture);
		try
		{
			_analysisEngine.SetAnalysisConfiguration("UsageAnalytics", dictionary);
		}
		catch (Exception ex2)
		{
			ULS.SendMappedEventTag(1663936u, ULSEvent.eventSearch_UsageAnalyticsAnalysisConfigFailed, UATimerJobId);
			ULS.SendTraceTag(1663937u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Monitorable, string.Format(CultureInfo.InvariantCulture, "Unable to set Analysis Configuration: {0}.", new object[1] { ex2.Message }));
			throw;
		}
		if (!flag)
		{
			ULS.SendTraceTag(1364111u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Eventstore dates used in Usage Analysis: StartDate: {0} EndDate: {1}. State was {2}", dictionary[UsageAnalyticsConstants.UaAnalysisStartDate], dictionary[UsageAnalyticsConstants.UaAnalysisEndDate], _analysisInfo.State);
		}
		try
		{
			_analysisEngine.StartAnalysis("UsageAnalytics");
			AnalysisStarted = true;
			ULS.SendTraceTag(1705354u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Starting analysis {0}", "UsageAnalytics");
			ULS.SendMappedEventTag(1406360u, ULSEvent.eventSearch_UsageAnalyticsAnalysisStarted, UATimerJobId, dictionary[UsageAnalyticsConstants.UaAnalysisStartDate], dictionary[UsageAnalyticsConstants.UaAnalysisEndDate]);
			if (!flag && OldAnalysisState != 0)
			{
				ULS.SendTraceTag(1877893u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "Resetting stored state tracked since last custom event store location run");
				OldAnalysisState = 0;
			}
		}
		catch (Exception ex3)
		{
			ULS.SendMappedEventTag(1406361u, ULSEvent.eventSearch_UsageAnalyticsAnalysisFailedToStart, UATimerJobId);
			ULS.SendTraceTag(1364112u, ULSCat.msoulscat_SEARCH_UsageAnalytics, (NumFailed >= MaxFailed) ? ULSTraceLevel.Monitorable : ULSTraceLevel.High, "Failed to start {0} due to Exception: {1}", "UsageAnalytics", ex3);
			return false;
		}
		LastAnalysisStartTime = _now.AddDays(-num);
		NextAnalysisRun = (flag2 ? _now : dateTime);
		NextRetryRun = _now.AddHours(3.0);
		return true;
	}

	private void HandleNormalMode(AnalysisState state)
	{
		if (!TimeToRunAnalysis())
		{
			switch (state)
			{
			case AnalysisState.Stopped:
				ULS.SendTraceTag(1364119u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Verbose, "Not time to run analysis yet. Next run is @ {0}", NextAnalysisRun);
				break;
			case AnalysisState.Failed:
				if (_now >= NextRetryRun)
				{
					NumFailed++;
					ULS.SendMappedEventTag(1647764u, ULSEvent.eventSearch_UsageAnalyticsAnalysisFailed, UATimerJobId, NumFailed.ToString(CultureInfo.InvariantCulture));
					ULS.SendTraceTag(1647765u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Analysis failed, Consecutive failures: {0}", NumFailed);
					RunStartAnalysis(useExistingDates: true);
					RetryFactor *= 2;
					DateTime dateTime = _now.AddHours(3 * RetryFactor);
					NextRetryRun = ((dateTime > NextAnalysisRun) ? NextAnalysisRun : dateTime);
				}
				break;
			}
			return;
		}
		RetryFactor = 1;
		ULS.SendTraceTag(1364120u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "It's about time to run analysis.");
		if (state != AnalysisState.Stopped && state != AnalysisState.Failed)
		{
			NumOverdue++;
			ULS.SendTraceTag(1364121u, ULSCat.msoulscat_SEARCH_UsageAnalytics, (NumOverdue >= MaxOverdue) ? ULSTraceLevel.High : ULSTraceLevel.Medium, "Analysis has not completed processing, postponing. State was {0}", _analysisInfo.State);
			SetPollingMode(JobPollingMode.Overdue);
			return;
		}
		if (state == AnalysisState.Failed)
		{
			NumFailed++;
			ULS.SendMappedEventTag(1406363u, ULSEvent.eventSearch_UsageAnalyticsAnalysisFailed, UATimerJobId, NumFailed.ToString(CultureInfo.InvariantCulture));
			ULS.SendTraceTag(1364122u, ULSCat.msoulscat_SEARCH_UsageAnalytics, (NumFailed >= MaxFailed) ? ULSTraceLevel.Monitorable : ULSTraceLevel.High, "Analysis has failed for {0} consecutive runs. Entering failure mode.", NumFailed.ToString(CultureInfo.InvariantCulture));
			SetPollingMode(JobPollingMode.Failure);
		}
		else
		{
			NumFailed = 0;
			ULS.SendMappedEventTag(1406364u, ULSEvent.eventSearch_UsageAnalyticsAnalysisSucceeded, UATimerJobId);
		}
		RunStartAnalysis();
	}

	private void HandleFailureMode(AnalysisState state)
	{
		SetPollingMode(JobPollingMode.Normal);
		if (state == AnalysisState.Failed)
		{
			NumFailed++;
			ULS.SendMappedEventTag(1406362u, ULSEvent.eventSearch_UsageAnalyticsAnalysisFailed, UATimerJobId, NumFailed.ToString(CultureInfo.InvariantCulture));
			if (NumFailed >= MaxFailed)
			{
				ULS.SendTraceTag(1364115u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Monitorable, "Analysis has failed {0} times in a row.", NumFailed);
			}
			ULS.SendTraceTag(1364116u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Clearing cache and scheduling analysis restart");
			_analysisEngine.ClearAnalysis("UsageAnalytics");
			NextRetryRun = _now;
		}
	}

	private void HandleOverdueMode(AnalysisState state)
	{
		NumOverdue = 0;
		switch (state)
		{
		case AnalysisState.Failed:
			NumFailed++;
			ULS.SendTraceTag(1364117u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Overdue Analysis failed. Entering failure mode");
			SetPollingMode(JobPollingMode.Failure);
			break;
		case AnalysisState.Stopped:
			ULS.SendTraceTag(1364118u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Overdue Analysis completed. Starting todays analysis.");
			SetPollingMode(JobPollingMode.Normal);
			break;
		}
		RunStartAnalysis();
	}

	private void HandleReprocessMode(AnalysisState state)
	{
		TimeSpan timeSpan = _now.Subtract(LastAnalysisStartTime);
		if (state == AnalysisState.Failed)
		{
			ULS.SendTraceTag(1406365u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Monitorable, "Processing events from {0} failed", LastAnalysisStartTime);
		}
		TimeSpan timeSpan2 = TimeSpan.FromDays(1.0).Add(TimeSpan.FromHours(1.0));
		if (timeSpan <= timeSpan2)
		{
			SetPollingMode(JobPollingMode.Normal);
		}
		RunStartAnalysis();
	}

	private void ExecuteUsageAnalytics()
	{
		_now = Now;
		if (IsSPFSKU())
		{
			return;
		}
		try
		{
			_searchApp = GetSearchServiceApplication();
		}
		catch (ServiceNotFoundException)
		{
			return;
		}
		if (!GetAnalysisEngine())
		{
			return;
		}
		_analysisInfo = _analysisEngine.GetAnalysis("UsageAnalytics");
		if (AnalysisStarted && _analysisInfo.State == AnalysisState.Stopped)
		{
			ULS.SendTraceTag(2396227u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Verbose, "Detected that previous analysis succeeded.");
			IEnumerable<SearchAnalyticsReportingDatabase> databases = _searchApp.AnalyticsReportingStores.Select((AnalyticsReportingStore store) => store.Database);
			Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.DropImportTablesForAnalysis("UsageAnalytics", databases);
			DateTime? lastRunCompletedTime = _analysisInfo.LastRunCompletedTime;
			if (lastRunCompletedTime.HasValue)
			{
				ULS.SendMappedEventTag(2396228u, ULSEvent.eventSearch_UsageAnalyticsAnalysisSucceeded, UATimerJobId);
				LastAnalysisCompleteTime = lastRunCompletedTime.Value;
				AnalysisStarted = false;
			}
			else
			{
				ULS.SendTraceTag(2396229u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "Could not determine last time Usage Analytics finished.");
			}
		}
		TimeSpan timeSpan = _now.Subtract(LastAnalysisCompleteTime);
		if (timeSpan.TotalHours >= 72.0)
		{
			ULS.SendMappedEventTag(2396226u, ULSEvent.eventSearch_UsageAnalyticsAnalysisNotRun, UATimerJobId, ((int)timeSpan.TotalHours).ToString(CultureInfo.InvariantCulture));
		}
		if (PollingMode != JobPollingMode.Normal && _analysisInfo.State != AnalysisState.Failed && _analysisInfo.State != AnalysisState.Stopped)
		{
			ULS.SendTraceTag(1364113u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Verbose, "Analysis is still running. Polling mode = {0}", PollingMode);
		}
		else
		{
			if (!CheckEventStore() || !GetEventTypeConfiguration())
			{
				return;
			}
			if (!string.IsNullOrEmpty(CustomEventLocation))
			{
				ULS.SendTraceTag(1877894u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Running custom events processing on events from {0}", CustomEventLocation);
				if (OldAnalysisState == 0)
				{
					OldAnalysisState = ((_analysisInfo.State == AnalysisState.Stopped) ? 1 : 2);
				}
				RunStartAnalysis();
				CustomEventLocation = null;
				return;
			}
			AnalysisState analysisState = _analysisInfo.State;
			if (OldAnalysisState != 0)
			{
				analysisState = ((OldAnalysisState != 1) ? AnalysisState.Failed : AnalysisState.Stopped);
				ULS.SendTraceTag(1877895u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Verbose, "Using stored analysis state: {0}", analysisState);
			}
			switch (PollingMode)
			{
			case JobPollingMode.Normal:
				HandleNormalMode(analysisState);
				break;
			case JobPollingMode.Failure:
				HandleFailureMode(analysisState);
				break;
			case JobPollingMode.Overdue:
				HandleOverdueMode(analysisState);
				break;
			case JobPollingMode.Reprocess:
				HandleReprocessMode(analysisState);
				break;
			default:
				throw new UsageAnalyticsJobException(string.Format(CultureInfo.InvariantCulture, "Invalid polling mode: {0}", new object[1] { PollingMode }));
			}
		}
	}

	public override void Execute(Guid targetInstanceId)
	{
		ULS.CorrelationStart(default(Guid));
		if (base.IsDisabled || base.Status != SPObjectStatus.Online)
		{
			ULS.SendTraceTag(1364123u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "Usage Analytics Timer Job is not enabled: IsDisabled={0} Status={1}", base.IsDisabled, base.Status);
			return;
		}
		ULS.SendTraceTag(1364124u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.VerboseEx, "Usage Analytics Timer job Exceute()");
		try
		{
			ExecuteUsageAnalytics();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1406366u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Monitorable, "Unexpected error in execute: {0}", ex);
		}
		finally
		{
			DisposeSystemClient();
			SaveStateIfChanged();
		}
		ULS.CorrelationEnd();
	}

	private bool IsSPFSKU()
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU())
		{
			if (TimeToRunAnalysis())
			{
				ULS.SendTraceTag(1979840u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Usage Analytics is disabled for the SPF SKU");
				NextAnalysisRun = new DateTime(_now.Year, _now.Month, _now.Day, HourOfNextRun, 0, 0).AddDays(1.0);
			}
			return true;
		}
		return false;
	}

	private void SaveStateIfChanged()
	{
		if (isDirty)
		{
			ULS.SendTraceTag(1364125u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "Timer job data has changed, saving to DB");
			Update();
			isDirty = false;
		}
		else
		{
			ULS.SendTraceTag(1364126u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Verbose, "Timer job data is un-changed, not saving to DB");
		}
	}

	private Dictionary<Guid, Dictionary<long, EventType>> ConvertEventTypeConfig()
	{
		Dictionary<Guid, Dictionary<long, EventType>> dictionary = new Dictionary<Guid, Dictionary<long, EventType>>();
		foreach (AnalyticsTenantConfig item in _tenantConfig)
		{
			Dictionary<long, EventType> dictionary2 = new Dictionary<long, EventType>();
			dictionary[item.RawTenantId] = dictionary2;
			ULS.SendTraceTag(1650711u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Verbose, "Adding {0} event type definitions for tenant id {1}, raw tenant id {2}", item.EventTypeDefinitions.Count, item.TenantId, item.RawTenantId);
			foreach (AnalyticsEventTypeDefinition eventTypeDefinition in item.EventTypeDefinitions)
			{
				EventType eventType = new EventType();
				eventType.EventTypeId = eventTypeDefinition.EventTypeId;
				eventType.AggregationType = eventTypeDefinition.AggregationType;
				eventType.RecentPopularityTimeframe = eventTypeDefinition.RecentPopularityTimeframe;
				eventType.RecommendationWeight = eventTypeDefinition.RecommendationWeight;
				eventType.TailTrimming = eventTypeDefinition.TailTrimming;
				eventType.EventRateWeight = eventTypeDefinition.RelevanceWeight;
				dictionary2[eventTypeDefinition.EventTypeId] = eventType;
			}
		}
		return dictionary;
	}

	private void HandleDeleteConfig(Dictionary<string, string> config)
	{
		if (PollingMode == JobPollingMode.Normal && _analysisInfo.State != AnalysisState.Failed)
		{
			try
			{
				if (config.ContainsKey(UsageAnalyticsConstants.UaDeleteConfig) && !string.IsNullOrEmpty(config[UsageAnalyticsConstants.UaDeleteConfig]))
				{
					AnalyticsReportingApi analyticsReportingApi = new AnalyticsReportingApi(_searchApp);
					Dictionary<Guid, List<DeleteConfig>> dictionary;
					try
					{
						dictionary = UsageAnalyticsConfig.DeserializeFromBase64<Dictionary<Guid, List<DeleteConfig>>>(config[UsageAnalyticsConstants.UaDeleteConfig]);
					}
					catch (SerializationException)
					{
						dictionary = new Dictionary<Guid, List<DeleteConfig>>();
						ULS.SendTraceTag(2883596u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Unable to deserialize DeleteConfig from previous analysis run. Ignoring it.");
					}
					foreach (Guid key in dictionary.Keys)
					{
						foreach (DeleteConfig item in dictionary[key])
						{
							analyticsReportingApi.ResetPendingDelete(key, item.SiteId, item.Scope, item.EventTypeId);
						}
					}
					ULS.SendTraceTag(1364110u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Cleared delete config from previous run.");
				}
			}
			catch (SPException ex2)
			{
				ULS.SendTraceTag(1906880u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Unable to clear pending deletes: {0}", ex2);
			}
		}
		config[UsageAnalyticsConstants.UaDeleteConfig] = UsageAnalyticsConfig.SerializeToBase64(GetDeleteConfig());
	}

	private void HandlePendingTenantRefeed(Dictionary<string, string> config)
	{
		Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor ssa = new Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor(_searchApp);
		ITenantDatabaseRepository tenantRepository = Microsoft.Office.Server.Search.TenantMapping.DatabaseHelper.GetTenantRepository(ssa);
		if (PollingMode == JobPollingMode.Normal && _analysisInfo.State != AnalysisState.Failed && config.ContainsKey("TenantRefeedList"))
		{
			string tenants = config["TenantRefeedList"];
			Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.ClearTenantsFromRefeedList(tenantRepository, "UsageAnalytics", tenants);
		}
		config["TenantRefeedList"] = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetPendingTenantIdsForRefeed(tenantRepository, "UsageAnalytics");
	}

	private void HandleTenantMoveImportRename(Dictionary<string, string> config)
	{
		IEnumerable<SearchAnalyticsReportingDatabase> databases = _searchApp.AnalyticsReportingStores.Select((AnalyticsReportingStore store) => store.Database);
		Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.RenameImportTablesForAnalysis("UsageAnalytics", databases);
		config["ProcessImportTables"] = (Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.ProcessingTablesExists("UsageAnalytics", databases) ? bool.TrueString : bool.FalseString);
	}

	private Dictionary<Guid, List<DeleteConfig>> GetDeleteConfig()
	{
		AnalyticsReportingApi analyticsReportingApi = new AnalyticsReportingApi(_searchApp);
		int batchSize = 8192;
		byte[] lastPartitionId = null;
		List<AnalyticsDataPendingDelete> list = new List<AnalyticsDataPendingDelete>();
		try
		{
			List<AnalyticsDataPendingDelete> allPendingDeletes = analyticsReportingApi.GetAllPendingDeletes(batchSize, ref lastPartitionId);
			while (allPendingDeletes != null && allPendingDeletes.Count > 0)
			{
				list.AddRange(allPendingDeletes);
				allPendingDeletes = analyticsReportingApi.GetAllPendingDeletes(batchSize, ref lastPartitionId);
			}
		}
		catch (Exception ex)
		{
			NumNoPurgeScopes++;
			ULS.SendMappedEventTag(1406367u, ULSEvent.eventSearch_UsageAnalyticsDeleteConfigNotAvailable, UATimerJobId);
			ULS.SendTraceTag(1406368u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Unable to retrieve pending deletes ({0}): {1}", NumNoPurgeScopes, ex);
		}
		NumNoPurgeScopes = 0;
		Dictionary<Guid, List<DeleteConfig>> dictionary = new Dictionary<Guid, List<DeleteConfig>>();
		foreach (AnalyticsDataPendingDelete item in list)
		{
			if (!dictionary.TryGetValue(item.RawTenantId, out var value))
			{
				value = new List<DeleteConfig>();
				dictionary[item.RawTenantId] = value;
			}
			value.Add(new DeleteConfig
			{
				EventTypeId = item.EventType,
				SiteId = item.SiteId,
				Scope = item.DeleteScope
			});
		}
		return dictionary;
	}

	internal static void RegisterJob(SearchServiceApplication ssa)
	{
		UsageAnalyticsJobDefinition value = ssa.SearchService.JobDefinitions.GetValue<UsageAnalyticsJobDefinition>(GetName(ssa.Id));
		if (value != null)
		{
			ULS.SendTraceTag(1364127u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "RegisterJob: Usage Analytics timer job already registered for ssa {0}", ssa.Id);
			return;
		}
		value = new UsageAnalyticsJobDefinition(ssa);
		SPSchedule schedule = SPSchedule.FromString("every 10 minutes");
		value.Schedule = schedule;
		value.Update();
		ULS.SendTraceTag(1364128u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "RegisterJob: Registered Usage Analytics timer job for ssa {0}", ssa.Id);
	}

	internal static void UnregisterJob(SearchServiceApplication ssa)
	{
		SearchService searchService = ssa.SearchService;
		if (searchService == null)
		{
			ULS.SendTraceTag(1364129u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Verbose, "UnregisterJob: Failed to get Search Service. Aborting job unregistration");
			return;
		}
		UsageAnalyticsJobDefinition value = searchService.JobDefinitions.GetValue<UsageAnalyticsJobDefinition>(GetName(ssa.Id));
		if (value != null)
		{
			ULS.SendTraceTag(1364130u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "UnregisterJob: Unregistered Usage Analytics timer job for ssa {0}", ssa.Id);
			value.Delete();
		}
		else
		{
			ULS.SendTraceTag(1679578u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "UnregisterJob: Usage Analytics timer job for ssa {0} was not registered", ssa.Id);
		}
	}

	private void StopAndClearAnalysis()
	{
		using SystemClient systemClient = GetSearchServiceApplication().GetSystemClient();
		AnalysisState state = GetAnalysisEngine(systemClient).GetAnalysis("UsageAnalytics").State;
		if (state != AnalysisState.Stopped && state != AnalysisState.Stopping && state != AnalysisState.Failed)
		{
			GetAnalysisEngine(systemClient).StopAnalysis("UsageAnalytics");
		}
		for (int i = 0; i < 600; i++)
		{
			Thread.Sleep(1000);
			state = GetAnalysisEngine(systemClient).GetAnalysis("UsageAnalytics").State;
			if (state == AnalysisState.Stopped || state == AnalysisState.Failed)
			{
				GetAnalysisEngine(systemClient).ClearAnalysis("UsageAnalytics");
				return;
			}
		}
		throw new TimeoutException("Timed out getting analysis into stopped state. Clear cache not performed.");
	}

	internal static void UpgradeJob(SearchServiceApplication application)
	{
		string name = GetName(application.Id);
		ULS.SendTraceTag(1679579u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.High, "Upgrading timer job {0}", name);
		SearchService local = SearchService.Local;
		if (local == null)
		{
			ULS.SendTraceTag(1679580u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "Failed to get Search Service. Aborting job upgrade");
			return;
		}
		UsageAnalyticsJobDefinition value = local.JobDefinitions.GetValue<UsageAnalyticsJobDefinition>(name);
		if (value == null)
		{
			ULS.SendTraceTag(1679581u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "Timer job {0} not registered. Aborting job upgrade", name);
			return;
		}
		value.StopAndClearAnalysis();
		value.Update();
		ULS.SendTraceTag(1679582u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Verbose, "Upgrade of timer job {0} complete", name);
	}

	private static SPServer GetServer(SearchServiceApplication application)
	{
		SPServer sPServer = null;
		if (application != null)
		{
			SearchServiceInstance searchServiceInstance = null;
			try
			{
				if (application.AdminComponent != null)
				{
					searchServiceInstance = application.AdminComponent.Server;
				}
				else
				{
					ULS.SendTraceTag(1647766u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "GetServer: SSA.AdminComponent == null");
				}
			}
			catch (Exception)
			{
			}
			if (searchServiceInstance != null)
			{
				ULS.SendTraceTag(1647767u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "GetServer: Binding timer job to AdminComponent server");
				sPServer = searchServiceInstance.Server;
			}
			else
			{
				ULS.SendTraceTag(1647768u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "GetServer: Binding timer job to local server, no AdminComponent exists");
				sPServer = SPServer.Local;
			}
		}
		if (sPServer != null && sPServer.Address != null)
		{
			ULS.SendTraceTag(1647769u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Medium, "GetServer: Bound timer job to {0}", sPServer.Address);
		}
		return sPServer;
	}

	internal void DebugDumpTimerJobValues()
	{
		ULS.SendTraceTag(1406369u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Verbose, "---- UA-TimerJob values ----");
		ULS.SendTraceTag(1406370u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Verbose, "_pollingMode={0}", _pollingMode);
		ULS.SendTraceTag(1406371u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Verbose, "_nextAnalysisRun={0}", _nextAnalysisRun);
		ULS.SendTraceTag(1406400u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Verbose, "_lastAnalysisStartTime={0}", _lastAnalysisStartTime);
		ULS.SendTraceTag(1406402u, ULSCat.msoulscat_SEARCH_UsageAnalytics, ULSTraceLevel.Verbose, "_RefeedToIndexOnNextRun={0}", _refeedToIndexOnNextRun);
	}

	private void SetValue<T>(ref T field, T value)
	{
		if (!EqualityComparer<T>.Default.Equals(field, value))
		{
			field = value;
			isDirty = true;
		}
	}
}
