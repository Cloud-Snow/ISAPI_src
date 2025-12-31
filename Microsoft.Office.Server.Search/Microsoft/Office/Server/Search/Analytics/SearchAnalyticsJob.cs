using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.Ceres.AnalysisEngine.Shared;
using Microsoft.Ceres.AnalysisEngine.Shared.Services;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.SearchCore.TenantMapping;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.TenantMapping;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

[Guid("f5abc6a0-b81a-458d-bd93-aa69c16883bd")]
public sealed class SearchAnalyticsJob : SearchAnalyticsJobBase
{
	public const string AnalysisName = "SearchAnalytics";

	private const string RefeedFromCacheMode = "RefeedFromCacheMode";

	[Persisted]
	private bool _forceRefeed;

	[Persisted]
	private Microsoft.Office.Server.Search.Analytics.RunStatus _lastRunStatusVal;

	internal override ULSCat UlsCategory => ULSCat.msoulscat_SEARCH_SearchAnalytics;

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchAnalytics_JobDesc, CultureInfo.CurrentCulture);

	internal override string AnalysisTypeName => "Microsoft.Ceres.SearchAnalytics.Analytics.MasterAnalysis, Microsoft.Ceres.SearchAnalytics.Analytics, Version={0}, Culture=neutral, PublicKeyToken={1}";

	protected override TimeSpan MaxTimespanWithUnsuccessfulAnalysis => TimeSpan.FromHours(96.0);

	public string GetDailyRunSchedule
	{
		get
		{
			SearchAnalyticsJob searchAnalyticsJob = (SearchAnalyticsJob)Clone();
			return searchAnalyticsJob.RunSheduleTimeOfDay.ToString("HH:mm", CultureInfo.InvariantCulture);
		}
	}

	private bool ForceRefeed
	{
		get
		{
			return _forceRefeed;
		}
		set
		{
			SetValue(ref _forceRefeed, value);
		}
	}

	private Microsoft.Office.Server.Search.Analytics.RunStatus LastRunStatus
	{
		get
		{
			return _lastRunStatusVal;
		}
		set
		{
			SetValue(ref _lastRunStatusVal, value);
		}
	}

	public SearchAnalyticsJob()
	{
	}

	public SearchAnalyticsJob(Guid ssaId, SPPersistedObject parent)
		: base(ssaId, "SearchAnalytics", parent)
	{
	}

	internal override void UpgradeJob()
	{
		StopAndClearAnalysis();
	}

	protected override void ExecuteInternal(IAnalysisEngineAgent analysisEngine)
	{
		ExecuteInternal(analysisEngine, startAnalysis: true);
	}

	protected override void ExecuteInternal(IAnalysisEngineAgent analysisEngine, bool startAnalysis)
	{
		if (analysisEngine == null)
		{
			throw new ArgumentNullException("analysisEngine");
		}
		bool flag = CurrentRunStartTime != DateTime.MinValue;
		base.LocalUlsLogSourceName = string.Format(CultureInfo.InvariantCulture, "{0}Timerjob-{1}", new object[2] { base.Name, base.SsaId });
		if ((DateTime.Now - base.LastRunCompletedTime).TotalHours >= MaxTimespanWithUnsuccessfulAnalysis.TotalHours)
		{
			ULS.SendMappedEventTag(2122971u, ULSEvent.eventSearch_SearchAnalyticsAnalysisDown3Days, base.LocalUlsLogSourceName, ((int)MaxTimespanWithUnsuccessfulAnalysis.TotalHours).ToString(CultureInfo.InvariantCulture), base.LastRunCompletedTime.ToString(CultureInfo.CurrentCulture));
		}
		if (!flag && NextScheduledRun > DateTime.Now)
		{
			ULS.SendTraceTag(1975172u, UlsCategory, ULSTraceLevel.Verbose, "{0} Not time to run analysis yet. Next run is @ {1}", base.UlsPrefix, NextScheduledRun);
			return;
		}
		AnalysisInfo analysis = analysisEngine.GetAnalysis("SearchAnalytics");
		if (analysis.CompletedRuns < base.CompletedRuns)
		{
			base.LastRunCompletedTime = DateTime.Now;
		}
		if (analysis.State != AnalysisState.Stopped && analysis.State != AnalysisState.Failed)
		{
			if (analysis.State == AnalysisState.Running && NextScheduledRun <= DateTime.Now)
			{
				ULS.SendMappedEventTag(2122967u, ULSEvent.eventSearch_SearchAnalyticsStartAnalysisOverdue, base.LocalUlsLogSourceName);
			}
			else
			{
				ULS.SendTraceTag(1975174u, UlsCategory, ULSTraceLevel.Verbose, "{0} Timerjob is skipped due to AnalysisState: {1}", base.UlsPrefix, analysis.State);
			}
			return;
		}
		if (flag)
		{
			if (analysis.State == AnalysisState.Stopped)
			{
				if (CompletedRunsIsIncremented(analysis.CompletedRuns))
				{
					ULS.SendTraceTag(1975175u, UlsCategory, ULSTraceLevel.High, "{0} Analysis {1} started at {2} has completed successfully", base.UlsPrefix, "SearchAnalytics", CurrentRunStartTime);
					ULS.SendMappedEventTag(2122968u, ULSEvent.eventSearch_SearchAnalyticsAnalysisCompleted, base.LocalUlsLogSourceName, analysis.Progress.ToString(CultureInfo.InvariantCulture));
					base.LastRunCompletedTime = DateTime.Now;
					base.NumFailedAnalysisRuns = 0;
					Dictionary<string, string> analysisConfiguration = analysisEngine.GetAnalysisConfiguration("SearchAnalytics");
					Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor ssa = new Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor(Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsPrefix, "SearchAnalytics"));
					ITenantDatabaseRepository tenantRepository = Microsoft.Office.Server.Search.TenantMapping.DatabaseHelper.GetTenantRepository(ssa);
					Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.ClearTenantsFromRefeedList(tenantRepository, "SearchAnalytics", analysisConfiguration.ContainsKey("TenantRefeedList") ? analysisConfiguration["TenantRefeedList"] : string.Empty);
				}
				else
				{
					ULS.SendMappedEventTag(2122969u, ULSEvent.eventSearch_SearchAnalyticsAnalysisStoppedBeforeCompletion, base.LocalUlsLogSourceName, analysis.Progress.ToString(CultureInfo.InvariantCulture));
				}
				LastRunCompletedStartTime = CurrentRunStartTime;
				CurrentRunStartTime = DateTime.MinValue;
				LastRunStatus = Microsoft.Office.Server.Search.Analytics.RunStatus.Successful;
			}
			else if (analysis.State == AnalysisState.Failed)
			{
				if (LastRunStatus == Microsoft.Office.Server.Search.Analytics.RunStatus.Successful)
				{
					if (LinksStoreInputIsCleared(analysisEngine))
					{
						ULS.SendTraceTag(3463239u, UlsCategory, ULSTraceLevel.High, "{0} SearchAnalytics failed but LinksStoreInput analysis was in cleared state. Restarting analysis next poll.", base.UlsPrefix);
						UpdateNextScheduledRun(NextAnalysisRunSchedule.NextTimerjobPoll);
					}
					else
					{
						analysisEngine.ClearAnalysis("SearchAnalytics");
						try
						{
							EnsureLinksStoreInputStopped(analysisEngine);
						}
						catch (InvalidOperationException ex)
						{
							string message = string.Format(CultureInfo.InvariantCulture, "Unable to stop {0}: {1}", new object[2] { "LinksStoreInput", ex.Message });
							throw new InvalidOperationException(message);
						}
						try
						{
							analysisEngine.ClearAnalysis("LinksStoreInput");
						}
						catch (InvalidOperationException ex2)
						{
							string message2 = string.Format(CultureInfo.InvariantCulture, "Unable to clear {0}: {1}", new object[2] { "LinksStoreInput", ex2.Message });
							throw new InvalidOperationException(message2);
						}
						UpdateNextScheduledRun(NextAnalysisRunSchedule.ThreeHours);
						LastRunStatus = Microsoft.Office.Server.Search.Analytics.RunStatus.FailedOnce;
					}
				}
				else if (LastRunStatus == Microsoft.Office.Server.Search.Analytics.RunStatus.FailedOnce)
				{
					UpdateNextScheduledRun(NextAnalysisRunSchedule.SixHours);
					LastRunStatus = Microsoft.Office.Server.Search.Analytics.RunStatus.FailedTwiceOrMore;
				}
				else
				{
					UpdateNextScheduledRun(NextAnalysisRunSchedule.TwelveHours);
				}
				base.NumFailedAnalysisRuns++;
				ULS.SendMappedEventTag(2122970u, ULSEvent.eventSearch_SearchAnalyticsAnalysisFailed, base.LocalUlsLogSourceName, base.NumFailedAnalysisRuns.ToString(CultureInfo.InvariantCulture));
				CurrentRunStartTime = DateTime.MinValue;
			}
		}
		if (NextScheduledRun.Ticks == 0)
		{
			HandleInitialAnalysisRun(analysisEngine);
		}
		if (!startAnalysis || !(NextScheduledRun <= DateTime.Now))
		{
			return;
		}
		if (LinksStoreInputIsCleared(analysisEngine))
		{
			ULS.SendTraceTag(3463240u, UlsCategory, ULSTraceLevel.High, "{0} LinksStoreInput analysis is in cleared state, postponing start.", base.UlsPrefix);
			UpdateNextScheduledRun(NextAnalysisRunSchedule.NextTimerjobPoll);
			return;
		}
		ULS.SendTraceTag(1975183u, UlsCategory, ULSTraceLevel.High, "{0} Starting analysis", base.UlsPrefix);
		try
		{
			StartAnalysis(analysisEngine);
			ULS.SendMappedEventTag(2122972u, ULSEvent.eventSearch_SearchAnalyticsAnalysisStarted, base.LocalUlsLogSourceName);
		}
		catch (Exception ex3)
		{
			ULS.SendMappedEventTag(2122973u, ULSEvent.eventSearch_SearchAnalyticsFailedToStartAnalysis, base.LocalUlsLogSourceName);
			ULS.SendTraceTag(1975186u, UlsCategory, ULSTraceLevel.Monitorable, "{0} Failed to start analysis due to Exception: {1}", base.UlsPrefix, ex3);
			UpdateNextScheduledRun(NextAnalysisRunSchedule.TwoHours);
		}
	}

	internal void HandleInitialAnalysisRun(IAnalysisEngineAgent analysisEngine)
	{
		AnalysisInfo analysis = analysisEngine.GetAnalysis("SearchAnalytics");
		if (analysis.CacheClear)
		{
			ULS.SendTraceTag(6058701u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "{0} Initial run. Analysis is cleared. Scheduling run immediately", base.UlsPrefix);
			UpdateNextScheduledRun(NextAnalysisRunSchedule.Immediately);
		}
		else if (analysis.CurrentRunStartedTime.HasValue && analysis.LastRunCompletedStartTime.HasValue && analysis.CurrentRunStartedTime > analysis.LastRunCompletedStartTime)
		{
			ULS.SendTraceTag(6058702u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "{0} Initial run. Last analysis started did not complete. Scheduling run immediately", base.UlsPrefix);
			UpdateNextScheduledRun(NextAnalysisRunSchedule.Immediately);
		}
		else if (analysis.LastRunCompletedStartTime.HasValue && (DateTime.Now - analysis.LastRunCompletedStartTime.Value).Days >= 1)
		{
			ULS.SendTraceTag(6058703u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "{0} Initial run. >=24 Hours since last completed run. Scheduling run immediately", base.UlsPrefix);
			UpdateNextScheduledRun(NextAnalysisRunSchedule.Immediately);
		}
		else
		{
			UpdateNextScheduledRun(NextAnalysisRunSchedule.NormalSchedule);
		}
	}

	private void StartAnalysis(IAnalysisEngineAgent analysisEngine)
	{
		Dictionary<string, string> analysisConfiguration = analysisEngine.GetAnalysisConfiguration("SearchAnalytics");
		analysisConfiguration["RefeedFromCacheMode"] = bool.FalseString;
		bool flag = false;
		if (ForceRefeed)
		{
			analysisConfiguration["RefeedFromCacheMode"] = bool.TrueString;
			ForceRefeed = false;
			flag = true;
		}
		Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor ssa = new Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor(Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsPrefix, "SearchAnalytics"));
		ITenantDatabaseRepository tenantRepository = Microsoft.Office.Server.Search.TenantMapping.DatabaseHelper.GetTenantRepository(ssa);
		analysisConfiguration["TenantRefeedList"] = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetPendingTenantIdsForRefeed(tenantRepository, "SearchAnalytics");
		analysisEngine.SetAnalysisConfiguration("SearchAnalytics", analysisConfiguration);
		UpdateNextScheduledRun(NextAnalysisRunSchedule.NormalSchedule);
		ULS.SendTraceTag(1975188u, UlsCategory, ULSTraceLevel.High, "{0} Starting analysis. Mode = {1}", base.UlsPrefix, flag ? "Refeed" : "Normal");
		base.CompletedRuns = analysisEngine.GetAnalysis("SearchAnalytics").CompletedRuns;
		analysisEngine.StartAnalysis("SearchAnalytics");
		CurrentRunStartTime = DateTime.Now;
	}

	private void StopAndClearAnalysis()
	{
		using SystemClient systemClient = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName).GetSystemClient();
		AnalysisState state = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, base.UlsLogSourceName, DisplayName).GetAnalysis(base.Name).State;
		if (state != AnalysisState.Stopped && state != AnalysisState.Stopping && state != AnalysisState.Failed)
		{
			Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, base.UlsLogSourceName, DisplayName).StopAnalysis(base.Name);
		}
		for (int i = 0; i < 600; i++)
		{
			Thread.Sleep(1000);
			state = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, base.UlsLogSourceName, DisplayName).GetAnalysis(base.Name).State;
			if (state == AnalysisState.Stopped || state == AnalysisState.Failed)
			{
				Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, base.UlsLogSourceName, DisplayName).ClearAnalysis(base.Name);
				return;
			}
		}
		throw new TimeoutException("Timed out getting analysis into stopped state. Clear cache not performed.");
	}

	public void SetDailyRunSchedule(string hourOfDayParam, string minutesParam)
	{
		int num = int.Parse(hourOfDayParam, CultureInfo.InvariantCulture);
		int num2 = int.Parse(minutesParam, CultureInfo.InvariantCulture);
		if (num >= 24 || num < 0 || num2 >= 60 || num2 < 0)
		{
			throw new ArgumentException("HourOfDay or minute parameter outside boundaries");
		}
		ULS.SendTraceTag(1975189u, UlsCategory, ULSTraceLevel.Medium, "{0} Updating analysis daily run schedule.", base.UlsPrefix);
		SearchAnalyticsJob searchAnalyticsJob = (SearchAnalyticsJob)Clone();
		searchAnalyticsJob.RunSheduleTimeOfDay = new DateTime(0L).AddHours(num).AddMinutes(num2);
		DateTime dateTime = DateTime.Today.AddHours(num).AddMinutes(num2);
		if (dateTime < DateTime.Now)
		{
			dateTime = dateTime.AddDays(1.0);
		}
		searchAnalyticsJob.NextScheduledRun = dateTime;
		ULS.SendTraceTag(1975190u, UlsCategory, ULSTraceLevel.Medium, "{0} Updating analysis run with new daily schedule. Next scheduled run @ {1}", base.UlsPrefix, searchAnalyticsJob.NextScheduledRun.ToString(CultureInfo.InvariantCulture));
		searchAnalyticsJob.SaveStateIfChanged();
	}

	public void ForceFullIndexUpdate()
	{
		SearchAnalyticsJob searchAnalyticsJob = (SearchAnalyticsJob)Clone();
		searchAnalyticsJob.StopAnalysis();
		searchAnalyticsJob.ForceRefeed = true;
		searchAnalyticsJob.SaveStateIfChanged();
		searchAnalyticsJob.StartAnalysis();
	}

	public override void ClearAnalysis()
	{
		using (SystemClient systemClient = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName).GetSystemClient())
		{
			IAnalysisEngineAgent analysisEngine = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, base.UlsLogSourceName, DisplayName);
			try
			{
				EnsureLinksStoreInputStopped(analysisEngine);
			}
			catch (InvalidOperationException ex)
			{
				string message = string.Format(CultureInfo.InvariantCulture, "Unable to stop {0}: {1}", new object[2] { "LinksStoreInput", ex.Message });
				throw new InvalidOperationException(message);
			}
		}
		try
		{
			ClearAnalysis("LinksStoreInput");
		}
		catch (InvalidOperationException ex2)
		{
			string message2 = string.Format(CultureInfo.InvariantCulture, "Unable to clear {0}: {1}", new object[2] { "LinksStoreInput", ex2.Message });
			throw new InvalidOperationException(message2);
		}
		base.ClearAnalysis();
	}

	private bool LinksStoreInputIsCleared(IAnalysisEngineAgent analysisEngine)
	{
		AnalysisInfo analysis = analysisEngine.GetAnalysis("LinksStoreInput");
		return analysis.CacheClear;
	}

	private void EnsureLinksStoreInputStopped(IAnalysisEngineAgent analysisEngine)
	{
		AnalysisInfo analysis = analysisEngine.GetAnalysis("LinksStoreInput");
		if (analysis.State != AnalysisState.Stopped && analysis.State != AnalysisState.Stopping)
		{
			analysisEngine.StopAnalysis("LinksStoreInput");
		}
		int num = 180;
		while (analysisEngine.GetAnalysis("LinksStoreInput").State != AnalysisState.Stopped)
		{
			Thread.Sleep(TimeSpan.FromSeconds(1.0));
			num--;
			if (num < 0)
			{
				throw new TimeoutException("Stop LinksStoreInput analysis timed out");
			}
		}
	}
}
