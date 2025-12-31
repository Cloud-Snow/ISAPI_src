using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Ceres.AnalysisEngine.Shared;
using Microsoft.Ceres.AnalysisEngine.Shared.Services;
using Microsoft.Ceres.Diagnostics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

[Guid("F6A24231-435C-408F-969F-5A7DCD8A73FD")]
public sealed class LinksStoreInputJob : AnalyticsJobBase
{
	public const string AnalysisName = "LinksStoreInput";

	private const string LinkDBChunkingInfoKey = "ChunkingInfo";

	[Persisted]
	private string _localUlsLogSourceName;

	internal string LocalUlsLogSourceName
	{
		get
		{
			return _localUlsLogSourceName;
		}
		set
		{
			SetValue(ref _localUlsLogSourceName, value);
		}
	}

	protected override TimeSpan MaxTimespanWithUnsuccessfulAnalysis => TimeSpan.FromHours(72.0);

	internal override string AnalysisTypeName => "Microsoft.Ceres.SearchAnalytics.Analytics.LinksStoreInput.LinksStoreInputAnalysis, Microsoft.Ceres.SearchAnalytics.Analytics, Version={0}, Culture=neutral, PublicKeyToken={1}";

	public LinksStoreInputJob()
	{
		SetAnalysisSchedule();
	}

	public LinksStoreInputJob(Guid ssaId, SPPersistedObject parent)
		: base(ssaId, "LinksStoreInput", parent)
	{
		SetAnalysisSchedule();
	}

	private void SetAnalysisSchedule()
	{
		TimeSpan interval = new TimeSpan(12, 0, 0);
		TimeSpan starttime = new TimeSpan(1, 0, 0);
		SetSchedule(interval, starttime, persist: false);
		FailureModel.RetriesBeforeClearCache = 3;
	}

	internal override bool CanStart()
	{
		if (SearchAnalyticsJobBase.IsAllLinkDbPartitionsAvailable(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName, UlsCategory, base.UlsPrefix))
		{
			ULS.SendTraceTag(3463235u, UlsCategory, ULSTraceLevel.Verbose, "{0} All link DB partitions available", base.UlsPrefix);
			return true;
		}
		ULS.SendMappedEventTag(3463236u, ULSEvent.eventSearch_LinksStoreInputLinkDatabaseNotAvailable, LocalUlsLogSourceName);
		ULS.SendTraceTag(3463237u, UlsCategory, ULSTraceLevel.High, "{0} Link DB is not available, attempting to start a new run of the {1} analysis is hence postponed until next timerjob poll", base.UlsPrefix, "LinksStoreInput");
		return false;
	}

	internal override void PreStartTasks()
	{
		base.PreStartTasks();
		Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi searchAnalyticsApi = new Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi(Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName));
		searchAnalyticsApi.IncrementIncrementalTimestamps();
		Dictionary<string, string> analysisConfiguration = base.AnalysisEngineAgent.GetAnalysisConfiguration("LinksStoreInput");
		analysisConfiguration["ChunkingInfo"] = Microsoft.Office.Server.Search.Analytics.LinkDBChunkingInfo.GetSerializedChunkingInfo(Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName));
		base.AnalysisEngineAgent.SetAnalysisConfiguration("LinksStoreInput", analysisConfiguration);
	}

	internal override void OnAnalysisCompleted()
	{
		base.OnAnalysisCompleted();
		Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi searchAnalyticsApi = new Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi(Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName));
		searchAnalyticsApi.UpdateIncrementalTimestamps();
		ULS.SendMappedEventTag(16922657u, ULSEvent.eventSearch_LinksStoreInputAnalysisCompleted, LocalUlsLogSourceName, 100);
	}

	internal override void OnNoRecentCompletions()
	{
		base.OnNoRecentCompletions();
		ULS.SendMappedEventTag(3463238u, ULSEvent.eventSearch_LinksStoreInputAnalysisDown3Days, LocalUlsLogSourceName, ((int)MaxTimespanWithUnsuccessfulAnalysis.TotalHours).ToString(CultureInfo.InvariantCulture), base.LastRunCompletedTime.ToString(CultureInfo.CurrentCulture));
	}

	internal override void RunFailureModel()
	{
		if (!SearchAnalyticsJobBase.IsAllLinkDbPartitionsAvailable(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName, UlsCategory, base.UlsPrefix))
		{
			NextScheduledRun = DateTime.Now.AddMinutes(1.0);
		}
		else
		{
			base.RunFailureModel();
		}
	}

	protected override void ExecuteInternal(IAnalysisEngineAgent analysisEngine)
	{
		LocalUlsLogSourceName = string.Format(CultureInfo.InvariantCulture, "{0}Timerjob-{1}", new object[2] { base.Name, base.SsaId });
		if (analysisEngine == null)
		{
			throw new ArgumentNullException("analysisEngine");
		}
		AnalysisInfo analysis = analysisEngine.GetAnalysis(base.Name);
		if (analysis.CacheClear)
		{
			ULS.SendTraceTag(7611147u, UlsCategory, ULSTraceLevel.Medium, "{0} Detected cache clear, scheduling next run immediately", base.UlsPrefix);
			NextScheduledRun = DateTime.Now;
		}
		base.ExecuteInternal(analysisEngine);
	}

	internal override void OnAnalysisAborted(AnalysisInfo analysisInfo)
	{
		base.OnAnalysisAborted(analysisInfo);
		ULS.SendMappedEventTag(16922658u, ULSEvent.eventSearch_LinksStoreInputAnalysisStoppedBeforeCompletion, LocalUlsLogSourceName, analysisInfo.Progress);
	}

	internal override void OnSuccessfulStart()
	{
		base.OnSuccessfulStart();
		ULS.SendMappedEventTag(16922659u, ULSEvent.eventSearch_LinksStoreInputAnalysisStarted, LocalUlsLogSourceName);
	}

	internal override void OnFailedToStart(Exception e)
	{
		ULS.SendMappedEventTag(16922688u, ULSEvent.eventSearch_LinksStoreInputFailedToStartAnalysis, LocalUlsLogSourceName);
		base.OnFailedToStart(e);
	}

	internal override void OnAnalysisFailed()
	{
		base.OnAnalysisFailed();
		ULS.SendMappedEventTag(16922689u, ULSEvent.eventSearch_LinksStoreInputAnalysisFailed, LocalUlsLogSourceName, base.NumFailedAnalysisRuns + 1);
	}

	internal override bool RunTimerJob(AnalysisState state)
	{
		bool flag = base.RunTimerJob(state);
		if (!flag)
		{
			ULS.SendMappedEventTag(16922690u, ULSEvent.eventSearch_LinksStoreInputStartAnalysisOverdue, LocalUlsLogSourceName);
		}
		return flag;
	}
}
