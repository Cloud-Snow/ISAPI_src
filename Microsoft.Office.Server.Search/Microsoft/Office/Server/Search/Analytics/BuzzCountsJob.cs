using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.SearchCore.TenantMapping;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Analytics.SignalStore;
using Microsoft.Office.Server.Search.TenantMapping;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

[Guid("4BFD59B4-5AF9-410D-A799-2AC3AB1324BF")]
public sealed class BuzzCountsJob : AnalyticsJobBase
{
	private const int IntervalInMinutes = 60;

	private const int StartTimeInHours = 1;

	public const string AnalysisName = "BuzzCounts";

	private const string LastSuccessfulProcessingTimeKey = "LastSuccessfulProcessingTime";

	private const string CurrentProcessingTimeKey = "CurrentProcessingTime";

	internal override string AnalysisTypeName => "Microsoft.Ceres.SearchAnalytics.Analytics.BuzzCounts.BuzzCounts, Microsoft.Ceres.SearchAnalytics.Analytics, Version={0}, Culture=neutral, PublicKeyToken={1}";

	public BuzzCountsJob()
	{
		SetAnalysisSchedule();
	}

	public BuzzCountsJob(Guid ssaId, SPPersistedObject parent)
		: base(ssaId, "BuzzCounts", parent)
	{
		SetAnalysisSchedule();
	}

	private void SetAnalysisSchedule()
	{
		TimeSpan interval = TimeSpan.FromMinutes(60.0);
		TimeSpan starttime = TimeSpan.FromHours(1.0);
		SetSchedule(interval, starttime, persist: false);
		FailureModel.RetriesBeforeClearCache = 3;
	}

	internal override bool CanStart()
	{
		Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi searchAnalyticsApi = new Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi(Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName));
		if (!searchAnalyticsApi.SignalStore.GetSignalstoreIncrementalTimestamps(out var incrementalStart, out var incrementalStop) || !incrementalStop.HasValue)
		{
			ULS.SendTraceTag(4788829u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.High, "Unable to determine time window from signal store, not starting BuzzCounts job");
			return false;
		}
		Dictionary<string, string> analysisConfiguration = base.AnalysisEngineAgent.GetAnalysisConfiguration("BuzzCounts");
		if (analysisConfiguration.ContainsKey("CurrentProcessingTime") && analysisConfiguration.ContainsKey("LastSuccessfulProcessingTime") && analysisConfiguration["CurrentProcessingTime"] == analysisConfiguration["LastSuccessfulProcessingTime"] && analysisConfiguration["CurrentProcessingTime"] == incrementalStart.Value.Ticks.ToString(CultureInfo.InvariantCulture))
		{
			ULS.SendTraceTag(4788830u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "No new data in signal store, not running BuzzCounts job.");
			return false;
		}
		return base.CanStart();
	}

	internal override void PreStartTasks()
	{
		base.PreStartTasks();
		SearchServiceApplication searchServiceApplication = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName);
		Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi searchAnalyticsApi = new Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi(searchServiceApplication);
		if (!searchAnalyticsApi.SignalStore.GetSignalstoreIncrementalTimestamps(out var incrementalStart, out var _) || !incrementalStart.HasValue)
		{
			ULS.SendTraceTag(4764675u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.High, "Not starting Buzz timer job");
			return;
		}
		Dictionary<string, string> analysisConfiguration = base.AnalysisEngineAgent.GetAnalysisConfiguration("BuzzCounts");
		if (!analysisConfiguration.TryGetValue("LastSuccessfulProcessingTime", out var value))
		{
			value = "0";
		}
		if (!analysisConfiguration.TryGetValue("CurrentProcessingTime", out var value2))
		{
			value2 = "0";
		}
		if (DateTime.FromBinary(Convert.ToInt64(value2, CultureInfo.InvariantCulture)) <= DateTime.FromBinary(Convert.ToInt64(value, CultureInfo.InvariantCulture)))
		{
			ULS.SendTraceTag(4788831u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "Buzz analysis ready for the {0} - {1} window", DateTime.FromBinary(Convert.ToInt64(value)), incrementalStart.Value);
			if (value == "0")
			{
				analysisConfiguration["LastSuccessfulProcessingTime"] = "0";
			}
			analysisConfiguration["CurrentProcessingTime"] = incrementalStart.Value.Ticks.ToString(CultureInfo.InvariantCulture);
		}
		else
		{
			ULS.SendTraceTag(4788832u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.High, "Last Buzz analysis did not complete, ready to rerun the {0} - {1} window", DateTime.FromBinary(Convert.ToInt64(value, CultureInfo.InvariantCulture)), DateTime.FromBinary(Convert.ToInt64(value2, CultureInfo.InvariantCulture)));
		}
		ITenantDatabaseRepository tenantRepository = Microsoft.Office.Server.Search.TenantMapping.DatabaseHelper.GetTenantRepository(new Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor(searchServiceApplication));
		analysisConfiguration["TenantRefeedList"] = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetPendingTenantIdsForRefeed(tenantRepository, "BuzzCounts");
		LinksStoreCollection linksStores = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName).LinksStores;
		Microsoft.Office.Server.Search.Analytics.BuzzCountTableAndSprocsHelper buzzCountTableAndSprocsHelper = new Microsoft.Office.Server.Search.Analytics.BuzzCountTableAndSprocsHelper(new Microsoft.Office.Server.Search.Analytics.SignalStore.LinksStoreCollectionWrapper(linksStores));
		ULS.SendTraceTag(4788833u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "Ensuring BuzzCountsTable & Sprocs exists. Provision what is missing.");
		buzzCountTableAndSprocsHelper.CreateBuzzCountsTablesAndSprocs();
		IEnumerable<SearchLinksDatabase> databases = linksStores.Select((LinksStore store) => store.Database);
		Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.RenameImportTablesForAnalysis("BuzzCounts", databases);
		analysisConfiguration["ProcessImportTables"] = (Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.ProcessingTablesExists("BuzzCounts", databases) ? bool.TrueString : bool.FalseString);
		base.AnalysisEngineAgent.SetAnalysisConfiguration("BuzzCounts", analysisConfiguration);
	}

	internal override void OnAnalysisCompleted()
	{
		base.OnAnalysisCompleted();
		Dictionary<string, string> analysisConfiguration = base.AnalysisEngineAgent.GetAnalysisConfiguration("BuzzCounts");
		if (!analysisConfiguration.ContainsKey("CurrentProcessingTime"))
		{
			ULS.SendTraceTag(4788835u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.High, "Buzz analysis configuration has no \"{0}\" variable", "CurrentProcessingTime");
			return;
		}
		ULS.SendTraceTag(4788864u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.High, "Buzz analysis completed successfully for the window; \"{0}\" - \"{1}\"", DateTime.FromBinary(Convert.ToInt64(analysisConfiguration["LastSuccessfulProcessingTime"], CultureInfo.InvariantCulture)), DateTime.FromBinary(Convert.ToInt64(analysisConfiguration["CurrentProcessingTime"], CultureInfo.InvariantCulture)));
		SearchServiceApplication searchServiceApplication = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName);
		if (analysisConfiguration.ContainsKey("ProcessImportTables") && analysisConfiguration["ProcessImportTables"] == bool.TrueString)
		{
			analysisConfiguration["ProcessImportTables"] = bool.FalseString;
			IEnumerable<SearchLinksDatabase> databases = searchServiceApplication.LinksStores.Select((LinksStore store) => store.Database);
			Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.DropImportTablesForAnalysis("BuzzCounts", databases);
		}
		if (analysisConfiguration.ContainsKey("TenantRefeedList"))
		{
			ITenantDatabaseRepository tenantRepository = Microsoft.Office.Server.Search.TenantMapping.DatabaseHelper.GetTenantRepository(new Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor(searchServiceApplication));
			string tenants = analysisConfiguration["TenantRefeedList"];
			Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.ClearTenantsFromRefeedList(tenantRepository, "BuzzCounts", tenants);
			analysisConfiguration["TenantRefeedList"] = string.Empty;
		}
		analysisConfiguration["LastSuccessfulProcessingTime"] = analysisConfiguration["CurrentProcessingTime"];
		base.AnalysisEngineAgent.SetAnalysisConfiguration("BuzzCounts", analysisConfiguration);
	}
}
