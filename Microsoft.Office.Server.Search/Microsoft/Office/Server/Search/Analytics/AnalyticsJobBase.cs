using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Microsoft.Ceres.AnalysisEngine.Shared;
using Microsoft.Ceres.AnalysisEngine.Shared.Services;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.Diagnostics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

public abstract class AnalyticsJobBase : SPPersistedObject
{
	private const int MaxPersistedRunTimes = 720;

	internal const string HardCacheDependencyFailureString = "hard dependancy cache";

	[Persisted]
	private TimeSpan _schedulingInterval = new TimeSpan(12, 0, 0);

	[Persisted]
	private TimeSpan _schedulingStartTime = new TimeSpan(0, 0, 0);

	[Persisted]
	internal List<List<DateTime>> AnalysisRunTimes = new List<List<DateTime>>();

	private Microsoft.Office.Server.Search.Analytics.JobScheduler scheduler;

	private Microsoft.Office.Server.Search.Analytics.AnalyticsJobFailureModel failureModel;

	[Persisted]
	private Guid _ssaIdVal;

	[Persisted]
	private string _ulsPrefix;

	[Persisted]
	private DateTime _nextScheduledRun = new DateTime(0L);

	[Persisted]
	private bool _isDisabled;

	[Persisted]
	private long _completedRuns;

	[Persisted]
	private DateTime _provisionTime = DateTime.Now;

	[Persisted]
	private DateTime _currentRunStartTime;

	[Persisted]
	private DateTime _lastRunCompletedStartTime = DateTime.Now.AddMinutes(-1.0);

	[Persisted]
	private int _numFailedAnalysisRuns;

	[Persisted]
	private DateTime _lastRunCompletedTime = DateTime.Now;

	internal virtual ULSCat UlsCategory => ULSCat.msoulscat_SEARCH_SearchAnalytics;

	internal TimeSpan SchedulingInterval => _schedulingInterval;

	internal TimeSpan SchedulingStartTime => _schedulingStartTime;

	protected internal IAnalysisEngineAgent AnalysisEngineAgent { get; set; }

	protected virtual TimeSpan MaxTimespanWithUnsuccessfulAnalysis => TimeSpan.FromHours(72.0);

	protected virtual int MaxAnalysisRunTimesThreshold => 5;

	internal virtual Microsoft.Office.Server.Search.Analytics.JobScheduler Scheduler
	{
		get
		{
			if (scheduler == null)
			{
				scheduler = new Microsoft.Office.Server.Search.Analytics.JobScheduler(this);
			}
			return scheduler;
		}
	}

	internal virtual Microsoft.Office.Server.Search.Analytics.AnalyticsJobFailureModel FailureModel
	{
		get
		{
			if (failureModel == null)
			{
				failureModel = new Microsoft.Office.Server.Search.Analytics.AnalyticsJobFailureModel(Scheduler);
			}
			return failureModel;
		}
	}

	public virtual string Description => string.Empty;

	public override string DisplayName => string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchAnalytics_JobName, CultureInfo.CurrentCulture), new object[1] { SsaId });

	internal abstract string AnalysisTypeName { get; }

	internal string UlsLogSourceName => string.Format(CultureInfo.InvariantCulture, "{0} job-{1}", new object[2] { base.Name, SsaId });

	internal bool AnalysisStartDisabled { get; set; }

	internal Guid SsaId
	{
		get
		{
			return _ssaIdVal;
		}
		set
		{
			SetValue(ref _ssaIdVal, value);
		}
	}

	protected string UlsPrefix
	{
		get
		{
			return _ulsPrefix;
		}
		private set
		{
			SetValue(ref _ulsPrefix, value);
		}
	}

	public virtual DateTime NextScheduledRun
	{
		get
		{
			return _nextScheduledRun;
		}
		set
		{
			if (_nextScheduledRun != value)
			{
				ULS.SendTraceTag(3150158u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Medium, "{0} Changing next scheduled run: {1} -> {2}", UlsPrefix, _nextScheduledRun, value);
			}
			SetValue(ref _nextScheduledRun, value);
		}
	}

	public bool JobScheduleDisabled
	{
		get
		{
			return _isDisabled;
		}
		set
		{
			SetValue(ref _isDisabled, value);
		}
	}

	protected long CompletedRuns
	{
		get
		{
			return _completedRuns;
		}
		set
		{
			SetValue(ref _completedRuns, value);
		}
	}

	protected bool IsDirty { get; set; }

	internal DateTime ProvisionTime
	{
		get
		{
			return _provisionTime;
		}
		set
		{
			SetValue(ref _provisionTime, value);
		}
	}

	internal virtual DateTime CurrentRunStartTime
	{
		get
		{
			return _currentRunStartTime;
		}
		set
		{
			SetValue(ref _currentRunStartTime, value);
		}
	}

	internal virtual DateTime LastRunCompletedStartTime
	{
		get
		{
			return _lastRunCompletedStartTime;
		}
		set
		{
			SetValue(ref _lastRunCompletedStartTime, value);
		}
	}

	protected int NumFailedAnalysisRuns
	{
		get
		{
			return _numFailedAnalysisRuns;
		}
		set
		{
			SetValue(ref _numFailedAnalysisRuns, value);
		}
	}

	protected DateTime LastRunCompletedTime
	{
		get
		{
			return _lastRunCompletedTime;
		}
		set
		{
			SetValue(ref _lastRunCompletedTime, value);
		}
	}

	protected AnalyticsJobBase()
	{
	}

	protected AnalyticsJobBase(Guid ssaId, string name, SPPersistedObject parent)
		: base(name, parent)
	{
		SsaId = ssaId;
		UlsPrefix = string.Format(CultureInfo.InvariantCulture, "[{0} Job]", new object[1] { name });
	}

	internal virtual void UpgradeJob()
	{
	}

	protected internal void AddAnalysisRunTime(DateTime start, DateTime stop)
	{
		DateTime dateTime = DateTime.Now.AddDays(-MaxAnalysisRunTimesThreshold);
		while ((AnalysisRunTimes.Count > 0 && AnalysisRunTimes[0][1] < dateTime) || AnalysisRunTimes.Count >= 720)
		{
			AnalysisRunTimes.RemoveAt(0);
		}
		AnalysisRunTimes.Add(new List<DateTime> { start, stop });
		IsDirty = true;
	}

	protected void SetSchedule(TimeSpan interval, TimeSpan starttime, bool persist)
	{
		if (interval < TimeSpan.Zero)
		{
			throw new ArgumentException("Interval must be non-negative");
		}
		if (starttime.TotalHours >= 24.0)
		{
			throw new ArgumentException("Start time must be less than 24 hours");
		}
		if (starttime < TimeSpan.Zero)
		{
			throw new ArgumentException("Start time must be non-negative");
		}
		SetValue(ref _schedulingInterval, interval);
		SetValue(ref _schedulingStartTime, starttime);
		ULS.SendTraceTag(3150153u, UlsCategory, ULSTraceLevel.Verbose, "{0} Using schedule interval {1} with start time {2}", UlsPrefix, interval, starttime);
		if (persist)
		{
			NextScheduledRun = Scheduler.NextStartTime;
			ULS.SendTraceTag(3150154u, UlsCategory, ULSTraceLevel.Medium, "{0} Persisting new schedule @ {1} for analysis", UlsPrefix, NextScheduledRun);
			SaveStateIfChanged();
			ULS.SendTraceTag(3150155u, UlsCategory, ULSTraceLevel.High, "{0} New schedule has been persisted: Interval={1}, StartTime={2}, NextScheduledRun={3}", UlsPrefix, SchedulingInterval, SchedulingStartTime, NextScheduledRun);
		}
	}

	public virtual void SetSchedule(TimeSpan interval, TimeSpan starttime)
	{
		SetSchedule(interval, starttime, persist: true);
	}

	protected void SkipCurrentSchedule()
	{
		NextScheduledRun = Scheduler.GetNextIntervalStartTime(Scheduler.CurrentTime);
	}

	protected virtual void ExecuteInternal(IAnalysisEngineAgent analysisEngine)
	{
		if (analysisEngine == null)
		{
			throw new ArgumentNullException("analysisEngine");
		}
		AnalysisEngineAgent = analysisEngine;
		TimeSpan timeSpan = Scheduler.CurrentTime - LastRunCompletedTime;
		if (timeSpan >= MaxTimespanWithUnsuccessfulAnalysis)
		{
			if (SchedulingInterval > MaxTimespanWithUnsuccessfulAnalysis)
			{
				ULS.SendTraceTag(3150156u, UlsCategory, ULSTraceLevel.Monitorable, "{0} Scheduling interval {1} is higher than MaxTimespanWithUnsuccessfulAnalysis {2}, you may receive false alerts", UlsPrefix, SchedulingInterval, MaxTimespanWithUnsuccessfulAnalysis);
			}
			OnNoRecentCompletions();
		}
		if (!Scheduler.IsRunning && !Scheduler.TimeToStart)
		{
			ULS.SendTraceTag(3150157u, UlsCategory, ULSTraceLevel.Verbose, "{0} Not time to run analysis yet. Next run is @ {1}", UlsPrefix, NextScheduledRun);
			return;
		}
		AnalysisInfo analysis = AnalysisEngineAgent.GetAnalysis(base.Name);
		if (analysis.CompletedRuns < CompletedRuns)
		{
			LastRunCompletedStartTime = Scheduler.CurrentTime;
			LastRunCompletedTime = LastRunCompletedStartTime;
		}
		if (RunTimerJob(analysis.State))
		{
			if (Scheduler.IsRunning)
			{
				CheckProgress(analysis);
			}
			if (Scheduler.NeverScheduledRun)
			{
				NextScheduledRun = Scheduler.NextStartTime;
			}
			if (TimeToStart())
			{
				DoStartAnalysis();
			}
		}
	}

	internal void Execute(IAnalysisEngineAgent analysisEngine)
	{
		if (JobScheduleDisabled || base.Status != SPObjectStatus.Online)
		{
			ULS.SendTraceTag(1975113u, UlsCategory, ULSTraceLevel.Medium, "{0} Job is disabled or service not online: IsDisabled={1} Status={2}", UlsPrefix, JobScheduleDisabled, base.Status);
			return;
		}
		ULS.SendTraceTag(1975114u, UlsCategory, ULSTraceLevel.Verbose, "{0} Initiating timerjob", UlsPrefix);
		try
		{
			ExecuteInternal(analysisEngine);
		}
		finally
		{
			SaveStateIfChanged();
		}
	}

	protected bool CompletedRunsIsIncremented(long numFromEngine)
	{
		if (numFromEngine > CompletedRuns)
		{
			CompletedRuns = numFromEngine;
			return true;
		}
		return false;
	}

	public void DisableJobSchedule()
	{
		AnalyticsJobBase analyticsJobBase = (AnalyticsJobBase)Clone();
		analyticsJobBase.JobScheduleDisabled = true;
		analyticsJobBase.SaveStateIfChanged();
	}

	public void EnableJobSchedule()
	{
		AnalyticsJobBase analyticsJobBase = (AnalyticsJobBase)Clone();
		analyticsJobBase.JobScheduleDisabled = false;
		analyticsJobBase.SaveStateIfChanged();
	}

	public virtual void StopAnalysis()
	{
		using SystemClient systemClient = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, SsaId, UlsLogSourceName, DisplayName).GetSystemClient();
		IAnalysisEngineAgent analysisEngine = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, UlsLogSourceName, DisplayName);
		AnalysisInfo analysis = analysisEngine.GetAnalysis(base.Name);
		if (analysis.State != AnalysisState.Stopped && analysis.State != AnalysisState.Stopping)
		{
			analysisEngine.StopAnalysis(base.Name);
		}
	}

	public virtual void StartAnalysis()
	{
		using SystemClient systemClient = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, SsaId, UlsLogSourceName, DisplayName).GetSystemClient();
		IAnalysisEngineAgent analysisEngine = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, UlsLogSourceName, DisplayName);
		AnalyticsJobBase analyticsJobBase = (AnalyticsJobBase)Clone();
		analyticsJobBase.AnalysisStartDisabled = true;
		analyticsJobBase.ExecuteInternal(analysisEngine);
		analyticsJobBase.AnalysisStartDisabled = false;
		analyticsJobBase.SaveStateIfChanged();
		AnalysisInfo analysis = analysisEngine.GetAnalysis(base.Name);
		if (analysis.State != AnalysisState.Stopped && analysis.State != AnalysisState.Failed)
		{
			string message = string.Format(CultureInfo.InvariantCulture, "Analysis needs to be in state stopped or failed to perform a start. Current state: {0}", new object[1] { analysis.State });
			throw new InvalidOperationException(message);
		}
		analyticsJobBase.NextScheduledRun = DateTime.Now.AddHours(-1.0);
		analyticsJobBase.ExecuteInternal(analysisEngine);
		analyticsJobBase.SaveStateIfChanged();
	}

	public virtual void ResumeAnalysis()
	{
		using SystemClient systemClient = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, SsaId, UlsLogSourceName, DisplayName).GetSystemClient();
		IAnalysisEngineAgent analysisEngine = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, UlsLogSourceName, DisplayName);
		AnalysisInfo analysis = analysisEngine.GetAnalysis(base.Name);
		if (analysis.State != AnalysisState.Paused)
		{
			string message = string.Format(CultureInfo.InvariantCulture, "Analysis resume requires state to be paused. Current state: {0}", new object[1] { analysis.State });
			throw new InvalidOperationException(message);
		}
		analysisEngine.StartAnalysis(base.Name);
	}

	public virtual void SuspendAnalysis()
	{
		using SystemClient systemClient = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, SsaId, UlsLogSourceName, DisplayName).GetSystemClient();
		IAnalysisEngineAgent analysisEngine = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, UlsLogSourceName, DisplayName);
		AnalysisInfo analysis = analysisEngine.GetAnalysis(base.Name);
		if (analysis.State != AnalysisState.Running)
		{
			string message = string.Format(CultureInfo.InvariantCulture, "Analysis not in state running. Current state: {0}", new object[1] { analysis.State });
			throw new InvalidOperationException(message);
		}
		analysisEngine.SuspendAnalysis(base.Name);
	}

	public virtual void ClearAnalysis()
	{
		ClearAnalysis(base.Name);
	}

	internal void ClearAnalysis(string analysisName)
	{
		using SystemClient systemClient = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, SsaId, UlsLogSourceName, DisplayName).GetSystemClient();
		IAnalysisEngineAgent analysisEngine = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, UlsLogSourceName, DisplayName);
		AnalysisInfo analysis = analysisEngine.GetAnalysis(analysisName);
		if (analysis.State != AnalysisState.Stopped && analysis.State != AnalysisState.Failed)
		{
			string message = string.Format(CultureInfo.InvariantCulture, "Analysis needs to be in state stopped or failed to clear cache. Current state: {0}", new object[1] { analysis.State });
			throw new InvalidOperationException(message);
		}
		analysisEngine.ClearAnalysis(analysisName);
	}

	public virtual AnalysisInfo GetAnalysisInfo()
	{
		using SystemClient systemClient = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, SsaId, UlsLogSourceName, DisplayName).GetSystemClient();
		return Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, UlsLogSourceName, DisplayName).GetAnalysis(base.Name);
	}

	public virtual Dictionary<string, string> GetAnalysisConfiguration()
	{
		using SystemClient systemClient = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, SsaId, UlsLogSourceName, DisplayName).GetSystemClient();
		return Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, UlsLogSourceName, DisplayName).GetAnalysisConfiguration(base.Name);
	}

	public virtual void RefreshAnalysisConfiguration()
	{
		using SystemClient systemClient = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, SsaId, UlsLogSourceName, DisplayName).GetSystemClient();
		Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, UlsLogSourceName, DisplayName).RefreshAnalysisConfiguration(base.Name);
	}

	internal virtual void SetAnalysisConfiguration(Dictionary<string, string> configuration)
	{
		using SystemClient systemClient = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, SsaId, UlsLogSourceName, DisplayName).GetSystemClient();
		Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, UlsLogSourceName, DisplayName).SetAnalysisConfiguration(base.Name, configuration);
	}

	internal virtual void SetAnalysisEngineConfiguration(Dictionary<string, string> configuration)
	{
		using SystemClient systemClient = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, SsaId, UlsLogSourceName, DisplayName).GetSystemClient();
		Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, UlsLogSourceName, DisplayName).SetAnalysisEngineConfiguration(configuration);
	}

	protected void SetValue<T>(ref T field, T value)
	{
		if (!EqualityComparer<T>.Default.Equals(field, value))
		{
			field = value;
			IsDirty = true;
		}
	}

	protected void SaveStateIfChanged()
	{
		if (IsDirty)
		{
			ULS.SendTraceTag(1975115u, UlsCategory, ULSTraceLevel.Verbose, "{0} Timer job data has changed, saving to DB", UlsPrefix);
			Update();
			IsDirty = false;
		}
		else
		{
			ULS.SendTraceTag(1975116u, UlsCategory, ULSTraceLevel.Verbose, "{0} Timer job data is un-changed, not saving to DB", UlsPrefix);
		}
	}

	internal virtual bool TimeToStart()
	{
		if (AnalysisStartDisabled)
		{
			ULS.SendTraceTag(4585431u, UlsCategory, ULSTraceLevel.Medium, "{0} Flag is set to prevent analysis start.", UlsPrefix);
			return false;
		}
		if (Scheduler.TimeToStart)
		{
			return CanStart();
		}
		return false;
	}

	internal virtual bool CanStart()
	{
		return true;
	}

	internal bool HasAnyOfDependenciesRunSinceLastSchedule(List<Tuple<string, bool>> deps)
	{
		string name = base.Name;
		Dictionary<string, string> analysisConfiguration = AnalysisEngineAgent.GetAnalysisConfiguration(name);
		AnalysisInfo analysis = AnalysisEngineAgent.GetAnalysis(name);
		DateTime? lastRunCompletedStartTime = analysis.LastRunCompletedStartTime;
		bool flag = !analysisConfiguration.ContainsKey("EnforceDependencies") || Convert.ToBoolean(analysisConfiguration["EnforceDependencies"], CultureInfo.InvariantCulture);
		if (!flag || !lastRunCompletedStartTime.HasValue)
		{
			ULS.SendTraceTag(5567104u, UlsCategory, ULSTraceLevel.Medium, "{0} Skipping dependency check. Check={1}, LastCompletedStartTime={2}", UlsPrefix, flag, lastRunCompletedStartTime);
			return true;
		}
		List<string> list = (from dep in deps
			where dep.Item2
			select dep.Item1).ToList();
		foreach (string item in list)
		{
			AnalysisInfo analysis2 = AnalysisEngineAgent.GetAnalysis(item);
			DateTime dateTime = analysis2.LastRunCompletedTime ?? DateTime.MinValue;
			DateTime value = dateTime;
			DateTime? dateTime2 = lastRunCompletedStartTime;
			if (value > dateTime2)
			{
				ULS.SendTraceTag(5567105u, UlsCategory, ULSTraceLevel.Medium, "{0} {1} has completed succesfully since last time {2} started.", UlsPrefix, item, name);
				return true;
			}
		}
		if (list.Any())
		{
			ULS.SendTraceTag(5567106u, UlsCategory, ULSTraceLevel.Medium, "{0} None of the dependent analyses have completed sucessfully since last schedule.", UlsPrefix);
			return false;
		}
		return true;
	}

	internal virtual void DoStartAnalysis()
	{
		try
		{
			PreStartTasks();
			CompletedRuns = AnalysisEngineAgent.GetAnalysis(base.Name).CompletedRuns;
			AnalysisEngineAgent.StartAnalysis(base.Name);
		}
		catch (Exception e)
		{
			OnFailedToStart(e);
			return;
		}
		CurrentRunStartTime = Scheduler.CurrentTime;
		NextScheduledRun = Scheduler.NextStartTime;
		OnSuccessfulStart();
	}

	internal virtual void PreStartTasks()
	{
		ULS.SendTraceTag(3150159u, UlsCategory, ULSTraceLevel.High, "{0} Starting analysis", UlsPrefix);
	}

	internal virtual void OnSuccessfulStart()
	{
		ULS.SendTraceTag(3150160u, UlsCategory, ULSTraceLevel.High, "{0} Started analysis", UlsPrefix);
	}

	internal virtual void OnNoRecentCompletions()
	{
		ULS.SendTraceTag(3150161u, UlsCategory, ULSTraceLevel.Unexpected, "{0} Analysis has not had a successful run during the last {1} hours.  Last successful run was {2}", UlsPrefix, (int)MaxTimespanWithUnsuccessfulAnalysis.TotalHours, LastRunCompletedTime);
	}

	internal virtual void OnFailedToStart(Exception e)
	{
		ULS.SendTraceTag(3150162u, UlsCategory, ULSTraceLevel.Monitorable, "{0} Failed to start analysis: {1}", UlsPrefix, e);
	}

	internal virtual bool RunTimerJob(AnalysisState state)
	{
		if (state == AnalysisState.Stopped || state == AnalysisState.Failed)
		{
			return true;
		}
		if (Scheduler.TimeToStart)
		{
			ULS.SendTraceTag(3150163u, UlsCategory, ULSTraceLevel.Medium, "{0} Time to start new analysis run is overdue, but skipping due to AnalysisState {1}", UlsPrefix, state);
		}
		else
		{
			ULS.SendTraceTag(3150164u, UlsCategory, ULSTraceLevel.Verbose, "{0} Timerjob is skipped due to AnalysisState: {1}", UlsPrefix, state);
		}
		return false;
	}

	internal virtual void CheckProgress(AnalysisInfo analysisInfo)
	{
		if (analysisInfo.State == AnalysisState.Stopped)
		{
			AnalysisStopped(analysisInfo);
		}
		else if (analysisInfo.State == AnalysisState.Failed)
		{
			AnalysisFailed(analysisInfo);
		}
	}

	internal virtual void AnalysisStopped(AnalysisInfo analysisInfo)
	{
		if (CompletedRunsIsIncremented(analysisInfo.CompletedRuns))
		{
			OnAnalysisCompleted();
			try
			{
				AddAnalysisRunTime(analysisInfo.LastRunCompletedStartTime.Value, analysisInfo.LastRunCompletedTime.Value);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(8765659u, UlsCategory, ULSTraceLevel.High, "{0} Unable to preserve run time for Analysis {1}. Start time:{2} Stop time:{3}. Exception: {4}", UlsPrefix, base.Name, analysisInfo.LastRunCompletedStartTime, analysisInfo.LastRunCompletedTime, ex.Message);
			}
			LastRunCompletedStartTime = CurrentRunStartTime;
			LastRunCompletedTime = Scheduler.CurrentTime;
			NumFailedAnalysisRuns = 0;
			NextScheduledRun = Scheduler.NextStartTime;
		}
		else
		{
			OnAnalysisAborted(analysisInfo);
		}
		CurrentRunStartTime = DateTime.MinValue;
	}

	internal virtual void OnAnalysisCompleted()
	{
		ULS.SendTraceTag(3150165u, UlsCategory, ULSTraceLevel.High, "{0} Analysis {1} started at {2} has completed successfully", UlsPrefix, base.Name, CurrentRunStartTime);
	}

	internal virtual void OnAnalysisAborted(AnalysisInfo analysisInfo)
	{
		ULS.SendTraceTag(3150166u, UlsCategory, ULSTraceLevel.High, "{0} Analysis {1} started at {2} was stopped before reaching completion ({3} percent completed)", UlsPrefix, base.Name, CurrentRunStartTime, analysisInfo.Progress);
	}

	internal virtual void AnalysisFailed(AnalysisInfo analysisInfo)
	{
		OnAnalysisFailed();
		NumFailedAnalysisRuns++;
		CurrentRunStartTime = DateTime.MinValue;
		RunFailureModel();
	}

	internal virtual void RunFailureModel()
	{
		AnalysisInfo analysis = AnalysisEngineAgent.GetAnalysis(base.Name);
		if (analysis.LastRunFailedErrorMsg.Contains("hard dependancy cache"))
		{
			ULS.SendTraceTag(4585432u, UlsCategory, ULSTraceLevel.High, "{0} Hard dependency failure. Last error msg was: {1}", UlsPrefix, analysis.LastRunFailedErrorMsg);
			NextScheduledRun = FailureModel.NextStartTimeAfterHardDependencyFailure;
		}
		else if (NumFailedAnalysisRuns > FailureModel.RetriesBeforeClearCache)
		{
			AnalysisEngineAgent.ClearAnalysis(base.Name);
			if (NumFailedAnalysisRuns > FailureModel.RetriesBeforeClearCache + 3)
			{
				NextScheduledRun = FailureModel.NextStartTimeAfterFailure;
			}
			else
			{
				NextScheduledRun = FailureModel.NextStartTimeAfterClear;
			}
		}
		else
		{
			NextScheduledRun = FailureModel.NextStartTimeAfterFailure;
		}
	}

	internal virtual void OnAnalysisFailed()
	{
		ULS.SendTraceTag(3150167u, UlsCategory, ULSTraceLevel.Monitorable, "{0} Analysis {1} started at {2} failed (consecutive failed runs: {3})", UlsPrefix, base.Name, CurrentRunStartTime, NumFailedAnalysisRuns + 1);
	}
}
