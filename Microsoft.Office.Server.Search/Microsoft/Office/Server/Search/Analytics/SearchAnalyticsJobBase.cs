using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using Microsoft.Ceres.AnalysisEngine.Shared;
using Microsoft.Ceres.AnalysisEngine.Shared.Services;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

public abstract class SearchAnalyticsJobBase : AnalyticsJobBase
{
	protected enum NextAnalysisRunSchedule
	{
		NormalSchedule,
		NextTimerjobPoll,
		Immediately,
		TwoHours,
		ThreeHours,
		SixHours,
		TwelveHours,
		SearchReportsNormalSchedule
	}

	private bool _dbIsAvailable = true;

	[Persisted]
	private string _localUlsLogSourceName;

	[Persisted]
	private DateTime _runSheduleTimeOfDayVal = new DateTime(0L);

	internal bool DbIsAvailable
	{
		get
		{
			return _dbIsAvailable;
		}
		set
		{
			_dbIsAvailable = value;
		}
	}

	protected string LocalUlsLogSourceName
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

	internal DateTime RunSheduleTimeOfDay
	{
		get
		{
			return _runSheduleTimeOfDayVal;
		}
		set
		{
			SetValue(ref _runSheduleTimeOfDayVal, value);
		}
	}

	protected SearchAnalyticsJobBase()
	{
	}

	protected SearchAnalyticsJobBase(Guid ssaId, string name, SPPersistedObject parent)
		: base(ssaId, name, parent)
	{
	}

	protected void UpdateNextScheduledRun(NextAnalysisRunSchedule nextRunTime)
	{
		switch (nextRunTime)
		{
		case NextAnalysisRunSchedule.NextTimerjobPoll:
			NextScheduledRun = DateTime.Now.AddMinutes(1.0);
			ULS.SendTraceTag(1975192u, UlsCategory, ULSTraceLevel.Medium, "{0} Schedule next run of analysis: next timerjob poll", base.UlsPrefix);
			break;
		case NextAnalysisRunSchedule.Immediately:
			NextScheduledRun = DateTime.Now;
			ULS.SendTraceTag(1975193u, UlsCategory, ULSTraceLevel.Medium, "{0} Schedule next run of analysis: immediately", base.UlsPrefix);
			break;
		case NextAnalysisRunSchedule.NormalSchedule:
			NextScheduledRun = DateTime.Today.AddDays((!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo()) ? 1 : 2).AddHours(RunSheduleTimeOfDay.Hour).AddMinutes(RunSheduleTimeOfDay.Minute);
			ULS.SendTraceTag(1975194u, UlsCategory, ULSTraceLevel.Medium, "{0} Normal analysis scheduling. Next scheduled run @ {1}", base.UlsPrefix, NextScheduledRun.ToString(CultureInfo.InvariantCulture));
			break;
		case NextAnalysisRunSchedule.TwoHours:
			NextScheduledRun = DateTime.Now.AddHours(2.0);
			ULS.SendTraceTag(2220806u, UlsCategory, ULSTraceLevel.Medium, "{0} Schedule next run of analysis in two hours. Next scheduled run @ {1}", base.UlsPrefix, NextScheduledRun.ToString(CultureInfo.InvariantCulture));
			break;
		case NextAnalysisRunSchedule.ThreeHours:
			NextScheduledRun = DateTime.Now.AddHours(3.0);
			ULS.SendTraceTag(2220807u, UlsCategory, ULSTraceLevel.Medium, "{0} Schedule next run of analysis in three hours. Next scheduled run @ {1}", base.UlsPrefix, NextScheduledRun.ToString(CultureInfo.InvariantCulture));
			break;
		case NextAnalysisRunSchedule.SixHours:
			NextScheduledRun = DateTime.Now.AddHours(6.0);
			ULS.SendTraceTag(2220808u, UlsCategory, ULSTraceLevel.Medium, "{0} Schedule next run of analysis in six hours. Next scheduled run @ {1}", base.UlsPrefix, NextScheduledRun.ToString(CultureInfo.InvariantCulture));
			break;
		case NextAnalysisRunSchedule.TwelveHours:
			NextScheduledRun = DateTime.Now.AddHours(12.0);
			ULS.SendTraceTag(2220809u, UlsCategory, ULSTraceLevel.Medium, "{0} Schedule next run of analysis in twelve hours. Next scheduled run @ {1}", base.UlsPrefix, NextScheduledRun.ToString(CultureInfo.InvariantCulture));
			break;
		case NextAnalysisRunSchedule.SearchReportsNormalSchedule:
			NextScheduledRun = DateTime.Today.AddDays(1.0).AddHours(RunSheduleTimeOfDay.Hour).AddMinutes(RunSheduleTimeOfDay.Minute);
			ULS.SendTraceTag(8169091u, UlsCategory, ULSTraceLevel.Medium, "{0} Normal analysis scheduling. Next scheduled run @ {1}", base.UlsPrefix, NextScheduledRun.ToString(CultureInfo.InvariantCulture));
			break;
		}
	}

	internal void CheckLinkDbConnections()
	{
		DbIsAvailable = IsAllLinkDbPartitionsAvailable();
		if (DbIsAvailable)
		{
			ULS.SendTraceTag(1975195u, UlsCategory, ULSTraceLevel.Verbose, "{0} All link DB partitions available", base.UlsPrefix);
		}
		else
		{
			ULS.SendMappedEventTag(2122974u, ULSEvent.eventSearch_SearchAnalyticsLinkDatabaseNotAvailable, LocalUlsLogSourceName);
		}
	}

	protected abstract void ExecuteInternal(IAnalysisEngineAgent analysisEngine, bool startAnalysis);

	internal bool IsAllLinkDbPartitionsAvailable()
	{
		return IsAllLinkDbPartitionsAvailable(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName, UlsCategory, base.UlsPrefix);
	}

	internal static bool IsAllLinkDbPartitionsAvailable(SPFarm farm, Guid ssaId, string ulsLogSourceName, string displayName, ULSCat ulsCategory, string ulsPrefix)
	{
		try
		{
			LinksStoreCollection linksStores = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(farm, ssaId, ulsLogSourceName, displayName).LinksStores;
			if (linksStores.Count == 0)
			{
				ULS.SendTraceTag(1975197u, ulsCategory, ULSTraceLevel.High, "{0} No search link stores", ulsPrefix);
				return false;
			}
			foreach (LinksStore item in (IEnumerable<LinksStore>)linksStores)
			{
				using SqlConnection sqlConnection = new SqlConnection(item.Database.DatabaseConnectionString);
				sqlConnection.Open();
			}
			return true;
		}
		catch (ServiceNotFoundException)
		{
			return false;
		}
		catch (SqlException)
		{
			return false;
		}
		catch (InvalidOperationException)
		{
			return false;
		}
		catch (ArgumentException)
		{
			return false;
		}
	}

	public override void StartAnalysis()
	{
		using SystemClient systemClient = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName).GetSystemClient();
		IAnalysisEngineAgent analysisEngine = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, base.UlsLogSourceName, DisplayName);
		SearchAnalyticsJobBase searchAnalyticsJobBase = (SearchAnalyticsJobBase)Clone();
		searchAnalyticsJobBase.ExecuteInternal(analysisEngine, startAnalysis: false);
		searchAnalyticsJobBase.SaveStateIfChanged();
		AnalysisInfo analysis = analysisEngine.GetAnalysis(base.Name);
		if (analysis.State != AnalysisState.Stopped && analysis.State != AnalysisState.Failed)
		{
			string message = string.Format(CultureInfo.InvariantCulture, "Analysis start requires state to be stopped or failed. Current state: {0}", new object[1] { analysis.State });
			throw new InvalidOperationException(message);
		}
		searchAnalyticsJobBase.UpdateNextScheduledRun(NextAnalysisRunSchedule.Immediately);
		searchAnalyticsJobBase.ExecuteInternal(analysisEngine);
		searchAnalyticsJobBase.SaveStateIfChanged();
	}
}
