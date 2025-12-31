using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using Microsoft.Ceres.AnalysisEngine.Shared;
using Microsoft.Ceres.AnalysisEngine.Shared.Services;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.Flighting;
using Microsoft.Ceres.SearchAnalytics.Analytics.DataExtractor;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Analytics.SignalStore;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

[Guid("195ED9AC-6757-49EB-A395-172F1A67B6E2")]
public sealed class SignalStoreInputJob : AnalyticsJobBase
{
	public const string AnalysisName = "SignalStoreInput";

	internal const string SignalStoreConnectionStringKey = "LinkDBConnectionString";

	private const string LinkDBChunkingInfoKey = "ChunkingInfo";

	private const string FullRematchKey = "FullRematch";

	private const string FullRematchIntervalKey = "FullRematchInterval";

	private const string LookupItemsInLinksStoreKey = "LookupItemsInLinksStore";

	[Persisted]
	private string localUlsLogSourceName;

	[Persisted]
	private DateTime lastFullRematch = DateTime.MinValue;

	internal string LocalUlsLogSourceName
	{
		get
		{
			return localUlsLogSourceName;
		}
		set
		{
			SetValue(ref localUlsLogSourceName, value);
		}
	}

	internal DateTime LastFullRematch
	{
		get
		{
			return lastFullRematch;
		}
		set
		{
			SetValue(ref lastFullRematch, value);
		}
	}

	internal TimeSpan FullRematchInteval => TimeSpan.FromHours(6.0);

	protected override TimeSpan MaxTimespanWithUnsuccessfulAnalysis => TimeSpan.FromHours(72.0);

	internal override string AnalysisTypeName => "Microsoft.Ceres.SearchAnalytics.Analytics.SignalStoreInput.SignalStoreInput, Microsoft.Ceres.SearchAnalytics.Analytics, Version={0}, Culture=neutral, PublicKeyToken={1}";

	public SignalStoreInputJob()
	{
		SetAnalysisSchedule();
	}

	public SignalStoreInputJob(Guid ssaId, SPPersistedObject parent)
		: base(ssaId, "SignalStoreInput", parent)
	{
		SetAnalysisSchedule();
	}

	private void SetAnalysisSchedule()
	{
		TimeSpan interval = TimeSpan.FromMinutes(1.0);
		TimeSpan starttime = new TimeSpan(1, 0, 0);
		SetSchedule(interval, starttime, persist: false);
		FailureModel.RetriesBeforeClearCache = 3;
	}

	internal override bool CanStart()
	{
		if (SearchAnalyticsJobBase.IsAllLinkDbPartitionsAvailable(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName, UlsCategory, base.UlsPrefix))
		{
			ULS.SendTraceTag(3687648u, UlsCategory, ULSTraceLevel.Verbose, "{0} All link DB partitions available", base.UlsPrefix);
			return true;
		}
		ULS.SendMappedEventTag(3687649u, ULSEvent.eventSearch_SearchAnalyticsLinkDatabaseNotAvailable, LocalUlsLogSourceName);
		ULS.SendTraceTag(3687650u, UlsCategory, ULSTraceLevel.High, "{0} Link DB is not available, attempting to start a new run of the {1} analysis is hence postponed until next timerjob poll", base.UlsPrefix, "SignalStoreInput");
		return false;
	}

	internal override void PreStartTasks()
	{
		base.PreStartTasks();
		Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi searchAnalyticsApi = new Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi(Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName));
		searchAnalyticsApi.SignalStore.IncrementSignalstoreIncrementalTimestamps();
		Dictionary<string, string> analysisConfiguration = base.AnalysisEngineAgent.GetAnalysisConfiguration("SignalStoreInput");
		analysisConfiguration["ChunkingInfo"] = Microsoft.Office.Server.Search.Analytics.LinkDBChunkingInfo.GetSerializedChunkingInfo(Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName));
		if (analysisConfiguration.ContainsKey("FullRematchInterval") && TimeSpan.TryParse(analysisConfiguration["FullRematchInterval"], out var result))
		{
			ULS.SendTraceTag(4981272u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "{0}: Full rematch time interval set to {1}. Next full rematch: {2}", LocalUlsLogSourceName, result, LastFullRematch + result);
		}
		else
		{
			result = FullRematchInteval;
		}
		if (DateTime.UtcNow.Subtract(LastFullRematch) > result)
		{
			analysisConfiguration["FullRematch"] = "true";
			LastFullRematch = DateTime.UtcNow;
			ULS.SendTraceTag(4981273u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "{0}: Perform full rematch. Next rematch: {1}", LocalUlsLogSourceName, LastFullRematch + result);
		}
		else
		{
			analysisConfiguration["FullRematch"] = "false";
		}
		analysisConfiguration["LinkDBConnectionString"] = searchAnalyticsApi.SignalStore.GetReportingStorePartition().DatabaseConnectionString;
		ULS.SendTraceTag(5854737u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "{0}: Using Signal Store in Reporting Database", LocalUlsLogSourceName);
		string text = (analysisConfiguration["DataExtractorLoggingLevel"] = DataExtractor.GetDataExtractorLoggingLevelFromAnalysisConfig(base.AnalysisEngineAgent.GetAnalysisConfiguration("PopularWithPeople")));
		ULS.SendTraceTag(5817798u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "{0}: DataExtractor logging level is {1}", LocalUlsLogSourceName, text);
		LinksStoreCollection linksStores = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName).LinksStores;
		if (VariantConfigurationCache.IsFeatureEnabled(ExpFeatureId.Follows))
		{
			Microsoft.Office.Server.Search.Analytics.FollowsTableAndSprocsHelper followsTableAndSprocsHelper = new Microsoft.Office.Server.Search.Analytics.FollowsTableAndSprocsHelper(new Microsoft.Office.Server.Search.Analytics.SignalStore.LinksStoreCollectionWrapper(linksStores));
			ULS.SendTraceTag(6387654u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "Ensuring Follows Table & Sprocs exists. Provision what is missing.");
			followsTableAndSprocsHelper.CreateObjects();
		}
		bool result2 = false;
		if (analysisConfiguration.ContainsKey("LookupItemsInLinksStore") && bool.TryParse(analysisConfiguration["LookupItemsInLinksStore"], out result2) && result2)
		{
			Microsoft.Office.Server.Search.Analytics.SignalStoreInputTableAndSprocsHelper signalStoreInputTableAndSprocsHelper = new Microsoft.Office.Server.Search.Analytics.SignalStoreInputTableAndSprocsHelper(new Microsoft.Office.Server.Search.Analytics.SignalStore.LinksStoreCollectionWrapper(linksStores));
			signalStoreInputTableAndSprocsHelper.CreateBatchLookupTypeAndSproc();
		}
		IEnumerable<SearchLinksDatabase> databases = linksStores.Select((LinksStore store) => store.Database);
		Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.RenameImportTablesForAnalysis("SignalStoreInput", databases);
		analysisConfiguration["ProcessImportTables"] = (Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.ProcessingTablesExists("SignalStoreInput", databases) ? bool.TrueString : bool.FalseString);
		base.AnalysisEngineAgent.SetAnalysisConfiguration("SignalStoreInput", analysisConfiguration);
	}

	internal override void OnAnalysisCompleted()
	{
		base.OnAnalysisCompleted();
		Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi searchAnalyticsApi = new Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi(Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName));
		searchAnalyticsApi.SignalStore.UpdateSignalstoreIncrementalTimestamps();
		Dictionary<string, string> analysisConfiguration = base.AnalysisEngineAgent.GetAnalysisConfiguration("SignalStoreInput");
		if (analysisConfiguration.ContainsKey("ProcessImportTables") && analysisConfiguration["ProcessImportTables"] == bool.TrueString)
		{
			SearchServiceApplication searchServiceApplication = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName);
			analysisConfiguration["ProcessImportTables"] = bool.FalseString;
			IEnumerable<SearchLinksDatabase> databases = searchServiceApplication.LinksStores.Select((LinksStore store) => store.Database);
			Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.DropImportTablesForAnalysis("SignalStoreInput", databases);
		}
		base.AnalysisEngineAgent.SetAnalysisConfiguration("SignalStoreInput", analysisConfiguration);
	}

	internal override void OnNoRecentCompletions()
	{
		base.OnNoRecentCompletions();
		ULS.SendMappedEventTag(3687651u, ULSEvent.eventSearch_SearchAnalyticsAnalysisDown3Days, LocalUlsLogSourceName, ((int)MaxTimespanWithUnsuccessfulAnalysis.TotalHours).ToString(CultureInfo.InvariantCulture), base.LastRunCompletedTime.ToString(CultureInfo.CurrentCulture));
	}

	internal override void RunFailureModel()
	{
		AnalysisInfo analysis = base.AnalysisEngineAgent.GetAnalysis("SignalStoreInput");
		if (!SearchAnalyticsJobBase.IsAllLinkDbPartitionsAvailable(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName, UlsCategory, base.UlsPrefix))
		{
			NextScheduledRun = DateTime.Now.AddMinutes(1.0);
		}
		else if (analysis.LastRunFailedErrorMsg.Contains("hard dependancy cache"))
		{
			ULS.SendTraceTag(3687680u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.High, "Not running failure model as analysis failed due to hard dependency. Last error msg was: {0}", analysis.LastRunFailedErrorMsg);
		}
		else
		{
			base.RunFailureModel();
		}
	}

	protected override void ExecuteInternal(IAnalysisEngineAgent analysisEngine)
	{
		LocalUlsLogSourceName = string.Format(CultureInfo.InvariantCulture, "{0}Timerjob-{1}", new object[2] { base.Name, base.SsaId });
		base.ExecuteInternal(analysisEngine);
	}
}
