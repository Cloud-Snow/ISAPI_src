using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Ceres.AnalysisEngine.Shared;
using Microsoft.Ceres.AnalysisEngine.Shared.Services;
using Microsoft.Ceres.Diagnostics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

[Guid("a38bf1e9-4de3-4561-ac11-d26961c6e495")]
public sealed class SearchReportsJob : SearchAnalyticsJobBase
{
	private const string SearchReportsDayParam = "SearchReportsAnalysis_AnalysisDay";

	private const string DateStringFormat = "yyyyMMdd";

	private const int MaxDaysToCatchUp = 3;

	public const string AnalysisName = "SearchReports";

	internal override ULSCat UlsCategory => ULSCat.msoulscat_SEARCH_SearchReports;

	public override string DisplayName => string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchReports_JobName, CultureInfo.CurrentCulture), new object[1] { base.SsaId });

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchReports_JobDesc, CultureInfo.CurrentCulture);

	internal override string AnalysisTypeName => "Microsoft.Ceres.SearchAnalytics.Analytics.SearchReportsAnalysis.SearchReportsAnalysis, Microsoft.Ceres.SearchAnalytics.Analytics, Version={0}, Culture=neutral, PublicKeyToken={1}";

	public SearchReportsJob()
	{
	}

	public SearchReportsJob(Guid ssaId, SPPersistedObject parent)
		: base(ssaId, "SearchReports", parent)
	{
		DateTime dateTime = DateTime.UtcNow.Date.AddHours(1.0).ToLocalTime();
		base.RunSheduleTimeOfDay = new DateTime(0L).AddHours(dateTime.Hour).AddMinutes(dateTime.Minute + 1);
	}

	internal override void UpgradeJob()
	{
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
			ULS.SendTraceTag(1975202u, UlsCategory, ULSTraceLevel.Monitorable, "{0} Search Reports has not had a successful run during the last {1} hours.  Last successful run was {2}", base.UlsPrefix, (int)MaxTimespanWithUnsuccessfulAnalysis.TotalHours, base.LastRunCompletedTime.ToString(CultureInfo.CurrentCulture));
		}
		if (!flag && NextScheduledRun > DateTime.Now)
		{
			ULS.SendTraceTag(1975198u, UlsCategory, ULSTraceLevel.Verbose, "{0} Not time to run analysis yet. Next run is @ {1}", base.UlsPrefix, NextScheduledRun);
			return;
		}
		AnalysisInfo analysis = analysisEngine.GetAnalysis("SearchReports");
		if (analysis.CompletedRuns < base.CompletedRuns)
		{
			base.LastRunCompletedTime = DateTime.Now;
		}
		if (analysis.State != AnalysisState.Stopped && analysis.State != AnalysisState.Failed)
		{
			ULS.SendTraceTag(1975199u, UlsCategory, ULSTraceLevel.Verbose, "{0} Timerjob is skipped due to AnalysisState: {0}", base.UlsPrefix, analysis.State);
			return;
		}
		CheckLinkDbConnections();
		if (flag)
		{
			if (analysis.State == AnalysisState.Stopped)
			{
				bool flag2 = CompletedRunsIsIncremented(analysis.CompletedRuns);
				if (flag2)
				{
					ULS.SendTraceTag(1975200u, UlsCategory, ULSTraceLevel.High, "{0} Analysis {1} started at {2} has completed successfully ({3} percent completed)", base.UlsPrefix, "SearchReports", CurrentRunStartTime, analysis.Progress);
					base.LastRunCompletedTime = DateTime.Now;
					base.NumFailedAnalysisRuns = 0;
				}
				else
				{
					ULS.SendTraceTag(2220810u, UlsCategory, ULSTraceLevel.High, "{0} Analysis was stopped before reaching completion ({2} percent completed)", base.UlsPrefix, analysis.Progress);
				}
				LastRunCompletedStartTime = CurrentRunStartTime;
				CurrentRunStartTime = DateTime.MinValue;
				if (flag2)
				{
					Dictionary<string, string> analysisConfiguration = analysisEngine.GetAnalysisConfiguration("SearchReports");
					analysisConfiguration["SearchReportsAnalysis_AnalysisDay"] = DateTime.ParseExact(analysisConfiguration["SearchReportsAnalysis_AnalysisDay"], "yyyyMMdd", CultureInfo.InvariantCulture).AddDays(1.0).ToString("yyyyMMdd", CultureInfo.InvariantCulture);
					analysisEngine.SetAnalysisConfiguration("SearchReports", analysisConfiguration);
				}
			}
			else if (analysis.State == AnalysisState.Failed)
			{
				base.NumFailedAnalysisRuns++;
				ULS.SendTraceTag(2220811u, UlsCategory, ULSTraceLevel.High, "{0} Analysis {1} started at {2} finished with state failed (consecutive failed runs: {3}).", base.UlsPrefix, "SearchReports", CurrentRunStartTime, base.NumFailedAnalysisRuns);
				CurrentRunStartTime = DateTime.MinValue;
			}
		}
		if (NextScheduledRun.Ticks == 0)
		{
			UpdateNextScheduledRun(NextAnalysisRunSchedule.Immediately);
		}
		if (!startAnalysis || !(NextScheduledRun <= DateTime.Now))
		{
			return;
		}
		ULS.SendTraceTag(1975203u, UlsCategory, ULSTraceLevel.Medium, "{0} Time to start a new analysis run.", base.UlsPrefix);
		if (!base.DbIsAvailable)
		{
			ULS.SendTraceTag(1975232u, UlsCategory, ULSTraceLevel.High, "{0} Link DB is not available, attempting to start a new run of the {1} analysis is hence postponed until next timerjob poll", base.UlsPrefix, "SearchReports");
			return;
		}
		ULS.SendTraceTag(1975233u, UlsCategory, ULSTraceLevel.High, "{0} Starting analysis", base.UlsPrefix);
		try
		{
			StartAnalysis(analysisEngine);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1975234u, UlsCategory, ULSTraceLevel.Monitorable, "{0} Failed to start analysis due to Exception: {1}", base.UlsPrefix, ex);
			UpdateNextScheduledRun(NextAnalysisRunSchedule.TwoHours);
		}
	}

	private void StartAnalysis(IAnalysisEngineAgent analysisEngine)
	{
		Dictionary<string, string> analysisConfiguration = analysisEngine.GetAnalysisConfiguration("SearchReports");
		bool flag = false;
		DateTime utcNow = DateTime.UtcNow;
		DateTime date = utcNow.Date;
		DateTime result;
		if (analysisConfiguration.ContainsKey("SearchReportsAnalysis_AnalysisDay"))
		{
			string s = analysisConfiguration["SearchReportsAnalysis_AnalysisDay"];
			if (!DateTime.TryParseExact(s, "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out result))
			{
				result = date.AddDays(-1.0);
				flag = true;
			}
		}
		else
		{
			result = date.AddDays(-1.0);
			flag = true;
		}
		if (result >= date)
		{
			ULS.SendTraceTag(2242764u, UlsCategory, ULSTraceLevel.High, "{0} Analysis is requested for the future or current day {1}. Ignore.", base.UlsPrefix, result);
			UpdateNextScheduledRun(NextAnalysisRunSchedule.SearchReportsNormalSchedule);
			return;
		}
		if (result.AddDays(1.0).AddHours(1.0) > utcNow)
		{
			ULS.SendTraceTag(2242765u, UlsCategory, ULSTraceLevel.High, "{0} One hour has not passed since the day {1}. Rescheduling analysis in 2 hours.", base.UlsPrefix, result);
			UpdateNextScheduledRun(NextAnalysisRunSchedule.TwoHours);
			return;
		}
		if (result.AddDays(3.0) < date)
		{
			DateTime dateTime = date.AddDays(-3.0);
			ULS.SendTraceTag(2242766u, UlsCategory, ULSTraceLevel.High, "{0} It's more than {1} days to catch up sice {2}. Skipping days till {3}.", base.UlsPrefix, 3, result, dateTime);
			result = dateTime;
			flag = true;
		}
		if (flag)
		{
			analysisConfiguration["SearchReportsAnalysis_AnalysisDay"] = result.ToString("yyyyMMdd", CultureInfo.InvariantCulture);
			analysisEngine.SetAnalysisConfiguration("SearchReports", analysisConfiguration);
		}
		if (result.AddDays(1.0) < date)
		{
			ULS.SendTraceTag(1975235u, UlsCategory, ULSTraceLevel.High, "{0} Search Reports needs to catch up, hence the search analytics analysis will be rescheduled", base.UlsPrefix);
			UpdateNextScheduledRun(NextAnalysisRunSchedule.TwoHours);
		}
		else
		{
			UpdateNextScheduledRun(NextAnalysisRunSchedule.SearchReportsNormalSchedule);
		}
		ULS.SendTraceTag(1975236u, UlsCategory, ULSTraceLevel.High, "{0} Starting analysis for {1}", base.UlsPrefix, result);
		base.CompletedRuns = analysisEngine.GetAnalysis("SearchReports").CompletedRuns;
		analysisEngine.StartAnalysis("SearchReports");
		CurrentRunStartTime = DateTime.Now;
	}
}
