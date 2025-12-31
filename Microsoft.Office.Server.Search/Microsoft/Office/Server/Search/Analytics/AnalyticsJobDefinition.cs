using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Ceres.AnalysisEngine.Shared;
using Microsoft.Ceres.AnalysisEngine.Shared.Services;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.Flighting;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Analytics.SignalStore;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

[Guid("205563AE-E747-495A-AF99-D6C0118512AA")]
public class AnalyticsJobDefinition : SPJobDefinition
{
	internal static readonly string JobScheduleString = "every 10 minutes";

	internal static readonly string UlsPrefix = "[Analytics Timer Job]";

	private static Dictionary<string, string> _supportedAnalysisJobTypeStrings = new Dictionary<string, string>
	{
		{
			"SearchAnalytics",
			typeof(SearchAnalyticsJob).AssemblyQualifiedName
		},
		{
			"SearchReports",
			typeof(SearchReportsJob).AssemblyQualifiedName
		},
		{
			"LinksStoreInput",
			typeof(LinksStoreInputJob).AssemblyQualifiedName
		}
	};

	private static Dictionary<string, string> _spoAnalysisJobTypeStrings = new Dictionary<string, string>
	{
		{
			"FeedbackAnalysis",
			typeof(FeedbackAnalysisJob).AssemblyQualifiedName
		},
		{
			"BuzzCounts",
			typeof(BuzzCountsJob).AssemblyQualifiedName
		},
		{
			"GraphIndexFeeder",
			typeof(GraphIndexFeederJob).AssemblyQualifiedName
		},
		{
			"PeopleRelations",
			typeof(PeopleRelationsJob).AssemblyQualifiedName
		},
		{
			"SignalStoreInput",
			typeof(SignalStoreInputJob).AssemblyQualifiedName
		},
		{
			"PopularWithPeople",
			typeof(PopularWithPeopleJob).AssemblyQualifiedName
		}
	};

	private static Dictionary<string, string> _unSupportedAnalysisJobTypeStrings = new Dictionary<string, string>();

	private static List<List<object>> DarkAnalysesJobInfo = new List<List<object>>
	{
		new List<object>
		{
			"ModernGroups",
			typeof(ModernGroupsJob).AssemblyQualifiedName,
			ExpFeatureId.ModernGroupsSuggestions
		},
		new List<object>
		{
			"QueryCompletionAnalysis",
			typeof(QueryCompletionAnalysisJob).AssemblyQualifiedName,
			ExpFeatureId.QueryCompletionAnalysisTimerJob
		},
		new List<object>
		{
			"QueryCompletionPersonalization",
			typeof(QueryCompletionPersonalizationAnalysisJob).AssemblyQualifiedName,
			ExpFeatureId.QueryCompletionPersonalizationAnalysis
		},
		new List<object>
		{
			"ExternalContent",
			typeof(ExternalContentJob).AssemblyQualifiedName,
			ExpFeatureId.PublicExternalContent
		},
		new List<object>
		{
			"TagCompletion",
			typeof(TagCompletionJob).AssemblyQualifiedName,
			ExpFeatureId.TagCompletion
		},
		new List<object>
		{
			"Tags",
			typeof(TagsJob).AssemblyQualifiedName,
			ExpFeatureId.Tags
		},
		new List<object>
		{
			"Doc2DocRecommendations",
			typeof(Doc2DocRecommendationsJob).AssemblyQualifiedName,
			ExpFeatureId.Doc2DocRecommendations
		},
		new List<object>
		{
			"EmailNotifications",
			typeof(EmailNotificationsJob).AssemblyQualifiedName,
			ExpFeatureId.EmailNotifications
		}
	};

	[Persisted]
	private readonly string _ssaDisplayName;

	[Persisted]
	private readonly Guid _ssaId;

	[Persisted]
	private DateTime _timeToLogSignalStoreStatistics = DateTime.UtcNow;

	[Persisted]
	private int _detectMisbehavingUsersNumberOfSignalsThreshold = 600;

	private string EventLogPrefix => string.Format(CultureInfo.InvariantCulture, "Analytics timer job-{0}", new object[1] { _ssaId });

	private static Dictionary<string, string> SupportedAnalysisJobTypeStrings
	{
		get
		{
			Dictionary<string, string> dictionary = _supportedAnalysisJobTypeStrings;
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo())
			{
				dictionary = MergeJobs(new Dictionary<string, string>[2] { _supportedAnalysisJobTypeStrings, _spoAnalysisJobTypeStrings });
			}
			RegisterDarkAnalyses(dictionary);
			return dictionary;
		}
	}

	private static Dictionary<string, string> UnsupportedAnalysisJobTypeStrings
	{
		get
		{
			Dictionary<string, string> dictionary = _unSupportedAnalysisJobTypeStrings;
			if (!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo())
			{
				dictionary = MergeJobs(new Dictionary<string, string>[2] { _unSupportedAnalysisJobTypeStrings, _spoAnalysisJobTypeStrings });
			}
			RegisterDarkAnalyses(dictionary, register: false);
			return dictionary;
		}
	}

	private static Dictionary<string, Type> SupportedAnalysisJobTypes => GetAnalysisJobTypes(SupportedAnalysisJobTypeStrings);

	private static Dictionary<string, Type> UnsupportedAnalysisJobTypes => GetAnalysisJobTypes(UnsupportedAnalysisJobTypeStrings);

	public IEnumerable<AnalyticsJobBase> Analyses
	{
		get
		{
			IList<AnalyticsJobBase> list = new List<AnalyticsJobBase>();
			foreach (KeyValuePair<string, Type> supportedAnalysisJobType in SupportedAnalysisJobTypes)
			{
				AnalyticsJobBase persistedObject;
				try
				{
					persistedObject = GetPersistedObject(supportedAnalysisJobType.Key, supportedAnalysisJobType.Value);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(3150175u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Monitorable, "{0} Failed to retrieve persisted object with type {1} for analysis {2}. Will try again later: {3}", UlsPrefix, supportedAnalysisJobType.Value, supportedAnalysisJobType.Key, ex);
					continue;
				}
				if (persistedObject != null)
				{
					list.Add(persistedObject);
				}
			}
			return list;
		}
	}

	public override string DisplayName => string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.Analytics_TimerJobName, CultureInfo.CurrentUICulture), new object[1] { _ssaDisplayName });

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.Analytics_TimerJobDesc, CultureInfo.CurrentUICulture);

	public AnalyticsJobDefinition()
	{
	}

	public AnalyticsJobDefinition(Guid ssaId, string ssaDisplayName, SearchService service, SearchServiceApplication application)
		: base(GetName(ssaId), service, GetServer(application), SPJobLockType.Job)
	{
		_ssaDisplayName = ssaDisplayName;
		_ssaId = ssaId;
	}

	private static void RegisterDarkAnalyses(Dictionary<string, string> jobs, bool register = true, bool logToUls = false)
	{
		foreach (List<object> item in DarkAnalysesJobInfo)
		{
			string text = (string)item[0];
			string value = (string)item[1];
			ExpFeatureId featureId = (ExpFeatureId)item[2];
			bool flag = VariantConfiguration.IsFeatureEnabled(featureId);
			if ((register && flag) || (!register && !flag))
			{
				if (logToUls)
				{
					ULS.SendTraceTag(3549088u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Medium, "Dark code for {0} job is [{1}]", text, register ? "ENABLED" : "DISABLED");
				}
				jobs[text] = value;
			}
			else if (((register && !flag) || (!register && flag)) && jobs.ContainsKey(text))
			{
				jobs.Remove(text);
			}
		}
	}

	private static Dictionary<string, string> MergeJobs(IEnumerable<Dictionary<string, string>> jobCollections)
	{
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		foreach (Dictionary<string, string> jobCollection in jobCollections)
		{
			foreach (KeyValuePair<string, string> item in jobCollection)
			{
				if (!dictionary.ContainsKey(item.Key))
				{
					dictionary.Add(item.Key, item.Value);
				}
			}
		}
		return dictionary;
	}

	private static void AddSupportedJobType(string analysisName, string typeName)
	{
		_supportedAnalysisJobTypeStrings[analysisName] = typeName;
	}

	private static void RemoveSupportedJobType(string analysisName)
	{
		_supportedAnalysisJobTypeStrings.Remove(analysisName);
	}

	private static void AddUnsupportedJobType(string analysisName, string typeName)
	{
		_unSupportedAnalysisJobTypeStrings[analysisName] = typeName;
	}

	private static void RemoveUnsupportedJobType(string analysisName)
	{
		_unSupportedAnalysisJobTypeStrings.Remove(analysisName);
	}

	private static Dictionary<string, Type> GetAnalysisJobTypes(Dictionary<string, string> analysesJobTypeStrings)
	{
		Dictionary<string, Type> dictionary = new Dictionary<string, Type>();
		foreach (KeyValuePair<string, string> analysesJobTypeString in analysesJobTypeStrings)
		{
			string text = analysesJobTypeString.Value;
			try
			{
				text = string.Format(CultureInfo.InvariantCulture, analysesJobTypeString.Value, new object[2] { "16.0.0.0", "71e9bce111e9429c" });
				Type type = Type.GetType(text);
				if (type == null)
				{
					throw new Microsoft.Office.Server.Search.Analytics.AnalyticsJobDefinitionException("Type.GetType() returned null");
				}
				dictionary[analysesJobTypeString.Key] = type;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(3150168u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Monitorable, "{0} Failed to get job type {1} for analysis {2}, will try again later. Error: {3}", UlsPrefix, text, analysesJobTypeString.Key, ex);
			}
		}
		return dictionary;
	}

	internal static void RegisterAnalysis(string analysisName, string jobTypeName)
	{
		if (SupportedAnalysisJobTypeStrings.ContainsKey(analysisName))
		{
			throw new ArgumentException("Analysis already registered");
		}
		AddSupportedJobType(analysisName, jobTypeName);
		ULS.SendTraceTag(3150169u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.High, "{0} Registered analysis {1} with job type {2} in the analytics timer job", UlsPrefix, analysisName, jobTypeName);
	}

	internal void RegisterAnalyses()
	{
		RegisterMissingPersistedObjects();
		using SystemClient systemClient = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, _ssaId, EventLogPrefix, DisplayName).GetSystemClient();
		RegisterMissingAnalyses(Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, EventLogPrefix, DisplayName));
	}

	private void UnregisterRemovedAnalyses(IAnalysisEngineAgent analysisEngine)
	{
		foreach (KeyValuePair<string, Type> unsupportedAnalysisJobType in UnsupportedAnalysisJobTypes)
		{
			string analysisName = unsupportedAnalysisJobType.Key;
			Type value = unsupportedAnalysisJobType.Value;
			try
			{
				AnalyticsJobBase persistedObject = GetPersistedObject(analysisName, value);
				if (persistedObject != null)
				{
					persistedObject.Delete();
					ULS.SendTraceTag(3150170u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.High, "{0} Deleted persisted object with job type {1} for analysis {2}", UlsPrefix, value, analysisName);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(3150171u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Monitorable, "{0} Failed to deleted persisted object with job type {1} for analysis {2}. Will try again later: {3}", UlsPrefix, value, analysisName, ex);
			}
			try
			{
				if (analysisEngine.GetAnalyses().Any((AnalysisInfo registered) => string.Equals(registered.Name, analysisName, StringComparison.OrdinalIgnoreCase)))
				{
					analysisEngine.UnregisterAnalysis(analysisName);
					ULS.SendTraceTag(3150172u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.High, "{0} Unregistered analysis {1} with job type {2} from the analysis engine", UlsPrefix, analysisName, value);
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(3150173u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Monitorable, "{0} Failed to unregister analysis {1} with job type {2} from the analysis engine. Will try again later: {3}", UlsPrefix, analysisName, value, ex2);
			}
		}
	}

	internal static void UnregisterAnalysis(string analysisName)
	{
		if (!SupportedAnalysisJobTypeStrings.ContainsKey(analysisName))
		{
			throw new KeyNotFoundException("Analysis is not registered");
		}
		string typeName = SupportedAnalysisJobTypeStrings[analysisName];
		RemoveSupportedJobType(analysisName);
		AddUnsupportedJobType(analysisName, typeName);
		ULS.SendTraceTag(3150174u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.High, "{0} Analysis {1} unregistered from the analytics timer job", UlsPrefix, analysisName);
	}

	internal static void RemoveAnalysisType(string analysisName)
	{
		RemoveSupportedJobType(analysisName);
		RemoveUnsupportedJobType(analysisName);
	}

	private AnalyticsJobBase GetPersistedObject(string analysisName, Type jobType)
	{
		Type typeFromHandle = typeof(AnalyticsJobDefinition);
		MethodInfo method = typeFromHandle.GetMethod("GetChild", new Type[1] { typeof(string) });
		MethodInfo methodInfo = method.MakeGenericMethod(jobType);
		return (AnalyticsJobBase)methodInfo.Invoke(this, new object[1] { analysisName });
	}

	private void AddPersistedObject(Type jobType)
	{
		Type[] types = new Type[2]
		{
			typeof(Guid),
			typeof(SPPersistedObject)
		};
		AnalyticsJobBase analyticsJobBase;
		try
		{
			ConstructorInfo constructor = jobType.GetConstructor(types);
			if (constructor == null)
			{
				throw new Microsoft.Office.Server.Search.Analytics.AnalyticsJobDefinitionException("Analytics job object missing constructor: (Guid ssaId, SPPersistedObject parent)");
			}
			analyticsJobBase = (AnalyticsJobBase)constructor.Invoke(new object[2] { _ssaId, this });
			if (analyticsJobBase == null)
			{
				throw new Microsoft.Office.Server.Search.Analytics.AnalyticsJobDefinitionException("Analytics job object was null");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(3150176u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Unexpected, "{0} Failed to create new persisted object of type {1}: {2}", UlsPrefix, jobType, ex);
			return;
		}
		try
		{
			analyticsJobBase.Update();
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(3150177u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Monitorable, "{0} Failed to update new persisted object of type {1}, will try again later. Error: {2}", UlsPrefix, jobType, ex2);
		}
	}

	private void RegisterMissingPersistedObjects()
	{
		foreach (KeyValuePair<string, Type> supportedAnalysisJobType in SupportedAnalysisJobTypes)
		{
			AnalyticsJobBase persistedObject;
			try
			{
				persistedObject = GetPersistedObject(supportedAnalysisJobType.Key, supportedAnalysisJobType.Value);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(3150178u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Monitorable, "{0} Failed to retrieve persisted object with type {1} for analysis {2}. Will try again later: {3}", UlsPrefix, supportedAnalysisJobType.Value, supportedAnalysisJobType.Key, ex);
				continue;
			}
			if (persistedObject == null)
			{
				ULS.SendTraceTag(3150179u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.High, "{0} Registering missing persisted object with type {1} for analysis {2}", UlsPrefix, supportedAnalysisJobType.Value, supportedAnalysisJobType.Key);
				AddPersistedObject(supportedAnalysisJobType.Value);
			}
		}
	}

	public AnalyticsJobBase GetAnalysis(Type type)
	{
		foreach (AnalyticsJobBase analysis in Analyses)
		{
			if (analysis.GetType() == type)
			{
				return analysis;
			}
		}
		return null;
	}

	private void AddAnalysisJobs(SPPersistedObject parent)
	{
		Type[] types = new Type[2]
		{
			typeof(Guid),
			typeof(SPPersistedObject)
		};
		foreach (KeyValuePair<string, Type> supportedAnalysisJobType in SupportedAnalysisJobTypes)
		{
			ULS.SendTraceTag(2168006u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.High, "{0} Creating {1} to handle the {2} analysis", UlsPrefix, supportedAnalysisJobType.Value, supportedAnalysisJobType.Key);
			AnalyticsJobBase analyticsJobBase = (AnalyticsJobBase)supportedAnalysisJobType.Value.GetConstructor(types).Invoke(new object[2] { _ssaId, parent });
			analyticsJobBase.Update();
		}
	}

	private static string GetName(Guid ssaId)
	{
		return string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.Analytics_TimerJobName), new object[1] { ssaId });
	}

	private void RegisterMissingAnalyses(IAnalysisEngineAgent analysisEngine)
	{
		IList<AnalysisInfo> analyses = analysisEngine.GetAnalyses();
		Dictionary<Type, string> dictionary = SupportedAnalysisJobTypes.ToDictionary((KeyValuePair<string, Type> x) => x.Value, (KeyValuePair<string, Type> x) => x.Key);
		foreach (AnalyticsJobBase analysis in Analyses)
		{
			if (!dictionary.ContainsKey(analysis.GetType()))
			{
				ULS.SendTraceTag(3150208u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Unexpected, "{0} Missing name for analysis type {1}", UlsPrefix, analysis.GetType());
				continue;
			}
			string name = dictionary[analysis.GetType()];
			if (!analyses.Any((AnalysisInfo registered) => string.Equals(registered.Name, name, StringComparison.OrdinalIgnoreCase)))
			{
				ULS.SendTraceTag(3150209u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.High, "{0} Registering Analysis {1} ({2}) with analysis engine", UlsPrefix, name, analysis.AnalysisTypeName);
				try
				{
					analysisEngine.RegisterAnalysis(name, analysis.AnalysisTypeName);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(3150210u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Monitorable, "{0} Failed to register analysis {1} with analysis engine, will try again: {2}", UlsPrefix, name, ex);
				}
			}
		}
	}

	public override void Execute(Guid targetInstanceId)
	{
		if (base.IsDisabled || base.Status != SPObjectStatus.Online)
		{
			ULS.SendTraceTag(1975119u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Medium, "{0} Job is disabled or service not online: IsDisabled={1} Status={2}", UlsPrefix, base.IsDisabled, base.Status);
			return;
		}
		ExecuteAnalyticsJobs();
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo())
		{
			bool ssaPaused = IsSSAPaused();
			ExecuteSignalStoreJobs(ssaPaused, new Microsoft.Office.Server.Search.Analytics.SignalStore.VariantConfigurationWrapper());
		}
	}

	internal virtual bool IsSSAPaused()
	{
		SearchServiceApplication searchServiceApplication = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, _ssaId, EventLogPrefix, _ssaDisplayName);
		return searchServiceApplication.IsPaused() != 0;
	}

	internal SearchServiceApplication GetSSA()
	{
		return Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, _ssaId, EventLogPrefix, _ssaDisplayName);
	}

	internal void CreateSignalStoreAndSetPermissions(Microsoft.Office.Server.Search.Analytics.SignalStore.SignalStore store)
	{
		try
		{
			ULS.SendTraceTag(6877325u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Verbose, "{0} Calling create signal store in timerjob", UlsPrefix);
			store.CreateSignalStoreAndSetPermissions();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6877326u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Unexpected, "{0} Got an exception when trying to create signal store and set permissions with exception {1}", UlsPrefix, ex);
		}
	}

	internal virtual bool ExecuteSignalStoreJobs(bool ssaPaused, Microsoft.Office.Server.Search.Analytics.SignalStore.IVariantConfiguration variantConfiguration)
	{
		if (ssaPaused)
		{
			ULS.SendTraceTag(4825891u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Medium, "{0} SSA is paused, will skip SignalStore jobs", UlsPrefix);
			return false;
		}
		SearchServiceApplication sSA = GetSSA();
		Microsoft.Office.Server.Search.Analytics.SignalStore.AnalyticsReportingStoreCollectionWrapper item = new Microsoft.Office.Server.Search.Analytics.SignalStore.AnalyticsReportingStoreCollectionWrapper(sSA.AnalyticsReportingStores);
		List<Microsoft.Office.Server.Search.Analytics.SignalStore.AbstractSignalStorePartitionCollection> list = new List<Microsoft.Office.Server.Search.Analytics.SignalStore.AbstractSignalStorePartitionCollection>();
		list.Add(item);
		Microsoft.Office.Server.Search.Analytics.SignalStore.SignalStore store = new Microsoft.Office.Server.Search.Analytics.SignalStore.SignalStore(new Microsoft.Office.Server.Search.Analytics.SignalStore.SignalStoreDbCollection(list));
		CreateSignalStoreAndSetPermissions(store);
		DeleteExpiredSignals();
		LogSignalStoreStatistics();
		if (variantConfiguration.IsFeatureEnabled(ExpFeatureId.SignalStoreTimerJobDetectMisbehavingUsers.ToString()))
		{
			DetectMisbehavingUsersAndAddToExclusionList();
			UnblockExpiredUsersInExcludedUsersList();
		}
		return true;
	}

	internal virtual void ExecuteAnalyticsJobs()
	{
		try
		{
			Dictionary<string, string> jobs = new Dictionary<string, string>();
			RegisterDarkAnalyses(jobs, register: true, logToUls: true);
			RegisterDarkAnalyses(jobs, register: false, logToUls: true);
			RegisterMissingPersistedObjects();
			using SystemClient systemClient = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, _ssaId, EventLogPrefix, DisplayName).GetSystemClient();
			IAnalysisEngineAgent analysisEngine = Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetAnalysisEngine(systemClient, EventLogPrefix, DisplayName);
			RegisterMissingAnalyses(analysisEngine);
			UnregisterRemovedAnalyses(analysisEngine);
			ULS.SendTraceTag(1975120u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Medium, "{0} Initiating the timerjobs for individual analyses", UlsPrefix);
			foreach (AnalyticsJobBase analysis in Analyses)
			{
				try
				{
					AnalyticsJobBase analyticsJobBase = (AnalyticsJobBase)analysis.Clone();
					analyticsJobBase.Execute(analysisEngine);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1975121u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Monitorable, "{0} Timerjob for {1} failed to run: {2}", UlsPrefix, analysis.Name, ex);
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1975122u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.High, "{0} Unable to run analytics jobs. Will try again next timerjob poll. Exception: {1}", UlsPrefix, ex2);
		}
		ULS.SendTraceTag(1975123u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Verbose, "{0} Timerjobs for individual analyses done", UlsPrefix);
	}

	private void LogSignalStoreStatistics()
	{
		try
		{
			if (!(_timeToLogSignalStoreStatistics <= DateTime.UtcNow))
			{
				return;
			}
			_timeToLogSignalStoreStatistics = DateTime.UtcNow.AddHours(2.0);
			Update();
			Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi searchAnalyticsApi = new Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi(Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, _ssaId, EventLogPrefix, DisplayName));
			Microsoft.Office.Server.Search.Analytics.SignalStore.SignalStoreStatisticsSummary signalStoreStatistics = searchAnalyticsApi.SignalStore.GetSignalStoreStatistics();
			foreach (Microsoft.Office.Server.Search.Analytics.SignalStore.SignalStoreStatistics signalStoreStatistics2 in signalStoreStatistics.SignalStoreStatisticsList)
			{
				SlapiLogSignalStoreStatistics(signalStoreStatistics2);
			}
			SlapiLogSignalStoreStatistics(signalStoreStatistics.AggregatedSignalStoreStatistics);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4338690u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.High, "{0} Error while fetching signal store statistics and logging to SLAPI. Will try again next timerjob poll. Exception: {1}", UlsPrefix, ex);
		}
	}

	private static void SlapiLogSignalStoreStatistics(Microsoft.Office.Server.Search.Analytics.SignalStore.SignalStoreStatistics s)
	{
		SignalStoreDatabaseStatistics signalStoreDatabaseStatistics = new SignalStoreDatabaseStatistics(s.LinksStoreName, s.ServerTotalDiskMb, s.ServerFreeDiskMb, s.SignalStoreDbLogTotalMb, s.SignalStoreDbLogUsedMb, s.SignalStoreDbLogFreeMb, s.SignalStoreDbTotalMb, s.SignalStoreDbFreeMb, s.SignalCount, s.SignalStoreTotalMb, s.SignalStoreDataMb, s.SignalStoreIndexSizeMb, s.SignalStoreFreeMb, s.AvgSignalFootPrintInBytes);
		signalStoreDatabaseStatistics.WriteLog();
	}

	private void DeleteExpiredSignals()
	{
		try
		{
			Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi searchAnalyticsApi = new Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi(Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, _ssaId, EventLogPrefix, DisplayName));
			searchAnalyticsApi.SignalStore.DeleteExpiredSignals();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(3760776u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.High, "{0} Error while checking for expired signals. Will try again next timerjob poll. Exception: {1}", UlsPrefix, ex);
		}
	}

	private void DetectMisbehavingUsersAndAddToExclusionList()
	{
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		try
		{
			Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi searchAnalyticsApi = new Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi(Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, _ssaId, EventLogPrefix, DisplayName));
			DateTime utcNow = DateTime.UtcNow;
			DateTime fromTime = utcNow.AddMinutes(-10.0);
			searchAnalyticsApi.SignalStore.DetectMisbehavingUsersAndAddToExclusionList(fromTime, utcNow, _detectMisbehavingUsersNumberOfSignalsThreshold);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4580114u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.High, "{0} Error while detecting misbehaving users. Will try again next timerjob poll. Exception: {1}", UlsPrefix, ex);
		}
		finally
		{
			stopwatch.Stop();
			ULS.SendTraceTag(4580115u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Medium, "{0} Used {1} seconds detecting misbehaving users.", UlsPrefix, stopwatch.Elapsed.TotalSeconds);
		}
	}

	private void UnblockExpiredUsersInExcludedUsersList()
	{
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		try
		{
			Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi searchAnalyticsApi = new Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi(Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, _ssaId, EventLogPrefix, DisplayName));
			TimeSpan timeSinceExpired = new TimeSpan(60, 0, 0, 0);
			searchAnalyticsApi.SignalStore.UnblockExpiredUsersInExcludedUsersList(timeSinceExpired);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4580116u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.High, "{0} Error while unblocking expired users in excluded users list. Will try again next timerjob poll. Exception: {1}", UlsPrefix, ex);
		}
		finally
		{
			stopwatch.Stop();
			ULS.SendTraceTag(4580117u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Medium, "{0} Used {1} seconds unblocking expired users.", UlsPrefix, stopwatch.Elapsed.TotalSeconds);
		}
	}

	internal void SetDetectMisbehavingUsersNumberOfSignalsThreshold(int threshold)
	{
		_detectMisbehavingUsersNumberOfSignalsThreshold = threshold;
		Update();
	}

	internal static void RegisterJob(SearchServiceApplication application)
	{
		Guid id = application.Id;
		ULS.SendTraceTag(1975124u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.High, "{0} Register Analytics Timer Job for SSA {1}", UlsPrefix, id);
		SearchService local = SearchService.Local;
		if (local == null)
		{
			ULS.SendTraceTag(1975125u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Monitorable, "{0} Search service not found, registering job failed for SSA {1}", UlsPrefix, id);
			return;
		}
		AnalyticsJobDefinition value = local.JobDefinitions.GetValue<AnalyticsJobDefinition>(GetName(id));
		if (value != null)
		{
			ULS.SendTraceTag(1975126u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Medium, "{0} Analytics timer job already registered for SSA {1}", UlsPrefix, id);
			return;
		}
		ULS.SendTraceTag(1975127u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Verbose, "{0} Analytics timer job for SSA {1}", UlsPrefix, id);
		value = new AnalyticsJobDefinition(id, application.DisplayName, local, application);
		SPSchedule schedule = SPSchedule.FromString(JobScheduleString);
		value.Schedule = schedule;
		value.IsDisabled = false;
		value.Update();
		value.AddAnalysisJobs(value);
		ULS.SendTraceTag(1975128u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.High, "{0} Analytics timer job installed for SSA {1}", UlsPrefix, id);
	}

	internal static void UnregisterJob(SearchServiceApplication application)
	{
		SearchService local = SearchService.Local;
		if (local == null)
		{
			ULS.SendTraceTag(1975129u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Medium, "{0} Failed to get Search Service. Aborting job unregistration", UlsPrefix);
			return;
		}
		AnalyticsJobDefinition value = local.JobDefinitions.GetValue<AnalyticsJobDefinition>(GetName(application.Id));
		if (value != null)
		{
			ULS.SendTraceTag(1975130u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.High, "{0} DELETING: {1}", UlsPrefix, "AnalyticsJobDefinition");
			value.Delete();
		}
	}

	internal static void UpgradeJob(SearchServiceApplication application)
	{
		string name = GetName(application.Id);
		ULS.SendTraceTag(1975131u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.High, "{0} Upgrading timer job {1}", UlsPrefix, name);
		SearchService local = SearchService.Local;
		if (local == null)
		{
			ULS.SendTraceTag(1975132u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Medium, "{0} Failed to get Search Service. Aborting job upgrade", UlsPrefix);
			return;
		}
		AnalyticsJobDefinition value = local.JobDefinitions.GetValue<AnalyticsJobDefinition>(name);
		if (value == null)
		{
			ULS.SendTraceTag(1975133u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Medium, "{0} Timer job {1} not registered. Aborting job upgrade", UlsPrefix, name);
			return;
		}
		foreach (AnalyticsJobBase analysis in value.Analyses)
		{
			try
			{
				analysis.UpgradeJob();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1975134u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Monitorable, "{0} Upgrade job failed for {1}. Exception: {2}", UlsPrefix, analysis.Name, ex);
				throw;
			}
		}
		value.Update();
		ULS.SendTraceTag(1975135u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Medium, "{0} Upgrade of timer job {1} complete", UlsPrefix, name);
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
					ULS.SendTraceTag(1975136u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Medium, "{0} GetServer: SSA.AdminComponent == null", UlsPrefix);
				}
			}
			catch (Exception)
			{
			}
			if (searchServiceInstance != null)
			{
				ULS.SendTraceTag(1975137u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Medium, "{0} GetServer: Binding timer job to AdminComponent server", UlsPrefix);
				sPServer = searchServiceInstance.Server;
			}
			else
			{
				ULS.SendTraceTag(1975138u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Medium, "{0} GetServer: Binding timer job to local server, no AdminComponent exists", UlsPrefix);
				sPServer = SPServer.Local;
			}
		}
		if (sPServer != null && sPServer.Address != null)
		{
			ULS.SendTraceTag(1975139u, ULSCat.msoulscat_SEARCH_AnalysisEngine, ULSTraceLevel.Medium, "{0} GetServer: Bound timer job to {1}", UlsPrefix, sPServer.Address);
		}
		return sPServer;
	}
}
