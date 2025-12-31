using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.Flighting;
using Microsoft.Ceres.SearchCore.TenantMapping;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Analytics.SignalStore;
using Microsoft.Office.Server.Search.TenantMapping;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

[Guid("2284E4E2-52A7-446B-A242-E58B7517B7B2")]
public sealed class GraphIndexFeederJob : AnalyticsJobBase
{
	public const string AnalysisName = "GraphIndexFeeder";

	private const string InfeedRematchKey = "FullRematch";

	private const string InfeedRematchIntervalKey = "InfeedRematchInterval";

	private const int DefaultInfeedRematchInterval = 24;

	private const int DefaultLogIntervalInHours = 24;

	private const string LogIntervalInHoursConfigKey = "LogIntervalInHours";

	private const string LogEdgeStatisticsConfigKey = "LogEdgeStatistics";

	private const int DbExpireTime = 30;

	private const int DbPurgeInterval = 1;

	[Persisted]
	private DateTime lastDbPurgeTime;

	[Persisted]
	private DateTime lastInfeedRematchTime;

	[Persisted]
	private DateTime lastLogTime;

	internal DateTime LastDbPurgeTime
	{
		get
		{
			return lastDbPurgeTime;
		}
		set
		{
			SetValue(ref lastDbPurgeTime, value);
		}
	}

	internal DateTime LastInfeedRematchTime
	{
		get
		{
			return lastInfeedRematchTime;
		}
		set
		{
			SetValue(ref lastInfeedRematchTime, value);
		}
	}

	internal DateTime LastLogTime
	{
		get
		{
			return lastLogTime;
		}
		set
		{
			SetValue(ref lastLogTime, value);
		}
	}

	internal override string AnalysisTypeName => "Microsoft.Ceres.SearchAnalytics.Analytics.GraphIndexFeeder.GraphIndexFeeder, Microsoft.Ceres.SearchAnalytics.Analytics, Version={0}, Culture=neutral, PublicKeyToken={1}";

	public GraphIndexFeederJob()
	{
		SetAnalysisSchedule();
	}

	public GraphIndexFeederJob(Guid ssaId, SPPersistedObject parent)
		: base(ssaId, "GraphIndexFeeder", parent)
	{
		SetAnalysisSchedule();
	}

	private void SetAnalysisSchedule()
	{
		TimeSpan interval = TimeSpan.FromMinutes(1.0);
		TimeSpan starttime = TimeSpan.FromHours(1.0);
		SetSchedule(interval, starttime, persist: false);
		FailureModel.RetriesBeforeClearCache = 3;
	}

	internal override void PreStartTasks()
	{
		SearchServiceApplication searchServiceApplication = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName);
		Microsoft.Office.Server.Search.Analytics.InfeedTableAndSprocsHelper infeedTableAndSprocsHelper = new Microsoft.Office.Server.Search.Analytics.InfeedTableAndSprocsHelper(new Microsoft.Office.Server.Search.Analytics.SignalStore.LinksStoreCollectionWrapper(searchServiceApplication.LinksStores));
		ULS.SendTraceTag(5019527u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "Ensuring Infeed table, indexes, type and sproc exists. Provision what is missing.");
		infeedTableAndSprocsHelper.CreateInfeedTablesAndSprocs();
		HandlePurgeExpiredEntriesFromInfeedTable(infeedTableAndSprocsHelper);
		Dictionary<string, string> analysisConfiguration = base.AnalysisEngineAgent.GetAnalysisConfiguration("GraphIndexFeeder");
		HandleInfeedRematch(analysisConfiguration);
		HandleFullLogInterval(analysisConfiguration);
		HandleSetTenantRefeedConfig(analysisConfiguration, searchServiceApplication);
		base.AnalysisEngineAgent.SetAnalysisConfiguration("GraphIndexFeeder", analysisConfiguration);
	}

	internal override void OnAnalysisCompleted()
	{
		ResetLogFlagInConfig();
		HandleClearTenantRefeed();
	}

	private void HandleSetTenantRefeedConfig(Dictionary<string, string> analysisConfig, SearchServiceApplication ssa)
	{
		ITenantDatabaseRepository tenantRepository = Microsoft.Office.Server.Search.TenantMapping.DatabaseHelper.GetTenantRepository(new Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor(ssa));
		analysisConfig["TenantRefeedList"] = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetPendingTenantIdsForRefeed(tenantRepository, "GraphIndexFeeder");
	}

	private void HandleClearTenantRefeed()
	{
		Dictionary<string, string> analysisConfiguration = base.AnalysisEngineAgent.GetAnalysisConfiguration("GraphIndexFeeder");
		if (analysisConfiguration.ContainsKey("TenantRefeedList"))
		{
			Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor ssa = new Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor(Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName));
			ITenantDatabaseRepository tenantRepository = Microsoft.Office.Server.Search.TenantMapping.DatabaseHelper.GetTenantRepository(ssa);
			string tenants = analysisConfiguration["TenantRefeedList"];
			Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.ClearTenantsFromRefeedList(tenantRepository, "GraphIndexFeeder", tenants);
		}
	}

	private void HandleInfeedRematch(Dictionary<string, string> analysisConfig)
	{
		int num = (analysisConfig.ContainsKey("InfeedRematchInterval") ? int.Parse(analysisConfig["InfeedRematchInterval"], CultureInfo.InvariantCulture) : 24);
		DateTime utcNow = DateTime.UtcNow;
		analysisConfig["FullRematch"] = bool.FalseString;
		if (LastInfeedRematchTime.AddHours(num) <= utcNow)
		{
			ULS.SendTraceTag(5325026u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.High, "Time to do a full rematch for infeed content ids");
			analysisConfig["FullRematch"] = bool.TrueString;
			LastInfeedRematchTime = utcNow;
		}
	}

	private void HandlePurgeExpiredEntriesFromInfeedTable(Microsoft.Office.Server.Search.Analytics.InfeedTableAndSprocsHelper infeedSqlHelper)
	{
		DateTime utcNow = DateTime.UtcNow;
		if (!(utcNow < LastDbPurgeTime.AddDays(1.0)))
		{
			DateTime dateTime = utcNow.AddDays(-30.0);
			ULS.SendTraceTag(5019528u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.High, "Time to purge expired entries from db table. Expiring entries older than {0}", dateTime);
			try
			{
				infeedSqlHelper.PurgeExpiredItems(dateTime);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(5019529u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Monitorable, "Purging of entries from infeed table failed: {0}", ex);
				return;
			}
			LastDbPurgeTime = utcNow;
		}
	}

	internal void HandleFullLogInterval(Dictionary<string, string> analysisConfig)
	{
		DateTime utcNow = DateTime.UtcNow;
		int num = ((analysisConfig.ContainsKey("LogIntervalInHours") && int.TryParse(analysisConfig["LogIntervalInHours"], out num)) ? num : 24);
		if (utcNow >= lastLogTime.AddHours(num))
		{
			analysisConfig["LogEdgeStatistics"] = bool.TrueString;
			LastLogTime = utcNow;
		}
	}

	internal void ResetLogFlagInConfig()
	{
		Dictionary<string, string> analysisConfiguration = base.AnalysisEngineAgent.GetAnalysisConfiguration("GraphIndexFeeder");
		if (analysisConfiguration.ContainsKey("LogEdgeStatistics") && Convert.ToBoolean(analysisConfiguration["LogEdgeStatistics"], CultureInfo.InvariantCulture))
		{
			analysisConfiguration["LogEdgeStatistics"] = bool.FalseString;
			base.AnalysisEngineAgent.SetAnalysisConfiguration("GraphIndexFeeder", analysisConfiguration);
		}
	}

	internal override bool CanStart()
	{
		List<Tuple<string, bool>> list = new List<Tuple<string, bool>>();
		list.Add(new Tuple<string, bool>("SignalStoreInput", item2: true));
		list.Add(new Tuple<string, bool>("PopularWithPeople", item2: true));
		list.Add(new Tuple<string, bool>("PeopleRelations", item2: true));
		list.Add(new Tuple<string, bool>("Tags", VariantConfigurationCache.IsFeatureEnabled(ExpFeatureId.Tags)));
		List<Tuple<string, bool>> deps = list;
		return HasAnyOfDependenciesRunSinceLastSchedule(deps);
	}
}
