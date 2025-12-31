using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Threading;
using Microsoft.Ceres.ContentEngine.ComponentClient;
using Microsoft.Ceres.ContentEngine.Services.ContentIntegrationEngine;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.Evaluation.Services;
using Microsoft.Ceres.NlpBase.Diagnostics;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("BE050FD8-3E83-4BD0-B49F-EA27BBE099CB")]
[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class QueryClassificationDictionaryUpdateTimerJobDefinition : Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase
{
	[Guid("30A21EE0-37E1-4baf-926E-244BEABCE48D")]
	internal class QueryClassificationDictionaryUpdateSettings : SPPersistedObject
	{
		[Persisted]
		private long lastUseTimeTicks;

		[Persisted]
		private long lastGetChangesTimeTicks;

		public DateTime LastUseTime
		{
			get
			{
				return new DateTime(lastUseTimeTicks);
			}
			set
			{
				lastUseTimeTicks = value.Ticks;
			}
		}

		public DateTime LastGetChangesTime
		{
			get
			{
				return new DateTime(lastGetChangesTimeTicks);
			}
			set
			{
				lastGetChangesTimeTicks = value.Ticks;
			}
		}

		public QueryClassificationDictionaryUpdateSettings(string name, SPPersistedObject parent, Guid id)
			: base(name, parent, id)
		{
		}

		public QueryClassificationDictionaryUpdateSettings()
		{
		}
	}

	private class TaxonomyDictionariesForUpdateCheck
	{
		private HashSet<Guid> sharedTermSets = new HashSet<Guid>();

		private HashSet<Tuple<Guid, Guid>> termSets = new HashSet<Tuple<Guid, Guid>>();

		public DateTime LastUseTime { get; set; }

		public void AddSharedTermSet(Guid termSetId)
		{
			sharedTermSets.Add(termSetId);
		}

		public void AddTermSet(Guid siteSubscriptionId, Guid termSetId)
		{
			Guid guid = new Guid("0C37852B-34D0-418E-91C6-2AC25AF4BE5B");
			termSets.Add(new Tuple<Guid, Guid>((siteSubscriptionId == Guid.Empty) ? guid : siteSubscriptionId, termSetId));
		}

		private bool Contains(Guid partitionId, Guid termSetId)
		{
			if (!sharedTermSets.Contains(termSetId))
			{
				return termSets.Contains(new Tuple<Guid, Guid>(partitionId, termSetId));
			}
			return true;
		}

		public bool ContainsAnyTermSetChange(IEnumerable<DataAccessManager.TermSetChange> termSetChanges)
		{
			foreach (DataAccessManager.TermSetChange termSetChange in termSetChanges)
			{
				if (Contains(termSetChange.PartitionId, termSetChange.TermSetId))
				{
					Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1355911u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Detected changes in TermSet ({0},{1}) at {2}.", termSetChange.PartitionId, termSetChange.TermSetId, termSetChange.ChangedTime);
					return true;
				}
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1355912u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.VerboseEx, "TermSet ({0},{1}) changed at {2} is not used for query classification.", termSetChange.PartitionId, termSetChange.TermSetId, termSetChange.ChangedTime);
			}
			return false;
		}
	}

	internal const string FlowName = "Microsoft.QueryClassificationDictionaryCompilationFlow";

	private const string DictionaryName = "QueryClassificationDictionary";

	private string logPrefix;

	private string LogPrefix
	{
		get
		{
			if (string.IsNullOrEmpty(logPrefix))
			{
				logPrefix = string.Format(CultureInfo.InvariantCulture, "QueryClassificationDictionaryUpdateTimerJob({0}): ", new object[1] { applicationId });
			}
			return logPrefix;
		}
	}

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QueryClassificationDictionaryUpdateTimerJobDescription);

	public QueryClassificationDictionaryUpdateTimerJobDefinition()
	{
	}

	public QueryClassificationDictionaryUpdateTimerJobDefinition(SearchServiceApplication application)
		: base(GetJobName(application), GetJobTitle(application), application, Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.GetServer(application))
	{
	}

	public static Microsoft.Office.Server.Search.Administration.QueryClassificationDictionaryUpdateTimerJobDefinition GetJob(SearchServiceApplication application)
	{
		return Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.GetJob<Microsoft.Office.Server.Search.Administration.QueryClassificationDictionaryUpdateTimerJobDefinition>(GetJobName(application));
	}

	private static string GetJobName(SearchServiceApplication application)
	{
		return string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.QueryClassificationDictionaryUpdateTimerJobName), new object[1] { application.Id.ToString() });
	}

	private static string GetJobTitle(SearchServiceApplication application)
	{
		return string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QueryClassificationDictionaryUpdateTimerJobName), new object[1] { application.DisplayName });
	}

	private QueryClassificationDictionaryUpdateSettings GetSettings()
	{
		try
		{
			QueryClassificationDictionaryUpdateSettings queryClassificationDictionaryUpdateSettings = base.SearchApplication.GetChild<QueryClassificationDictionaryUpdateSettings>(base.Name);
			if (queryClassificationDictionaryUpdateSettings == null)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1355870u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Could not retrieve existing Query Classification settings, trying to create ...");
				queryClassificationDictionaryUpdateSettings = new QueryClassificationDictionaryUpdateSettings(base.Name, base.SearchApplication, Guid.NewGuid());
				queryClassificationDictionaryUpdateSettings.Update();
			}
			return queryClassificationDictionaryUpdateSettings;
		}
		catch (Exception)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1355871u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Failed to create QueryClassificationDictionaryUpdateSettings");
			throw;
		}
	}

	public override void Delete()
	{
		QueryClassificationDictionaryUpdateSettings child = base.SearchApplication.GetChild<QueryClassificationDictionaryUpdateSettings>(base.Name);
		if (child != null)
		{
			child.Delete();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2409302u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Deleted persisted settings for the timer job QueryClassificationDictionaryUpdateTimerJobDefinition.");
		}
		base.Delete();
	}

	protected override void ExecuteTimerJob()
	{
		//IL_0215: Unknown result type (might be due to invalid IL or missing references)
		//IL_021c: Expected O, but got Unknown
		if (base.SearchApplication == null)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(889690u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, LogPrefix + "SSA not found. Finish job.");
			return;
		}
		if (base.SearchApplication.Status != SPObjectStatus.Online)
		{
			Microsoft.Ceres.Diagnostics.ULSEvent.eventQueryClassificationTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.QueryClassificationDictionaryCompilationFlow", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), "Search application status is not online.");
			return;
		}
		if (base.SearchApplication.IsPaused() != 0)
		{
			if (base.SearchApplication.IsPaused() != 2)
			{
				Microsoft.Ceres.Diagnostics.ULSEvent.eventQueryClassificationTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.QueryClassificationDictionaryCompilationFlow", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), "Search application status is paused.");
				return;
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2409303u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, LogPrefix + "Search application is in backup/restore state.");
		}
		SPObjectStatus managedMetaDataServiceStatus = base.SearchApplication.GetManagedMetaDataServiceStatus();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1622499u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "QueryClassificationDictionaryUpdateTimerJob: Managed Metadata Service status: {0}.", managedMetaDataServiceStatus);
		if (managedMetaDataServiceStatus != SPObjectStatus.Online)
		{
			Microsoft.Ceres.Diagnostics.ULSEvent.eventQueryClassificationTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.QueryClassificationDictionaryCompilationFlow", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), (managedMetaDataServiceStatus == SPObjectStatus.Disabled) ? "QueryClassificationDictionaryUpdateTimerJob: Quitting timer job since Managed Metadata Service has not been provisioned or started" : $"QueryClassificationDictionaryUpdateTimerJob: Quitting timer job since Managed Metadata Service has a status of :{managedMetaDataServiceStatus}");
			return;
		}
		if (!base.SearchApplication.GetTermStoreAvailability())
		{
			Microsoft.Ceres.Diagnostics.ULSEvent.eventQueryClassificationTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.QueryClassificationDictionaryCompilationFlow", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), "Quitting timer job since TermStore is not online.");
			return;
		}
		QueryClassificationDictionaryUpdateSettings settings = GetSettings();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(889693u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, LogPrefix + "Starting... SSA Name={0}, LastGetChanges={1}, LastConfigUse={2}", base.SearchApplication.DisplayName, settings.LastGetChangesTime, settings.LastUseTime);
		Microsoft.Ceres.Diagnostics.ULSEvent.eventQueryClassificationTimerJobStarted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId);
		if (IsCompilationNeeded(settings, out var newLastUseTime, out var newLastGetChangesTime))
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1355872u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Running compilation...");
			try
			{
				using SystemClient systemClient = base.SearchApplication.GetSystemClient();
				CtsConnection val = new CtsConnection(systemClient);
				try
				{
					DoExecute(val);
				}
				finally
				{
					((IDisposable)val)?.Dispose();
				}
			}
			catch (Exception ex)
			{
				Microsoft.Ceres.Diagnostics.ULSEvent.eventQueryClassificationTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.QueryClassificationDictionaryCompilationFlow", Microsoft.Office.Server.Diagnostics.ULS.CorrelationGetVisibleID(), ex.ToString());
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_Format_FlowFailed), new object[2]
				{
					"Microsoft.QueryClassificationDictionaryCompilationFlow",
					Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID()
				}));
			}
		}
		else
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1355873u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.VerboseEx, "NOT running compilation.");
		}
		Microsoft.Ceres.Diagnostics.ULSEvent.eventQueryClassificationTimerJobCompleted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1355874u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.VerboseEx, "lastUseTimeTicks={0}, newLastUseTimeTicks={1}, lastGetChangesTimeTicks={2}, newLastGetChangesTimeTicks={3}", settings.LastUseTime.Ticks, newLastUseTime.Ticks, settings.LastGetChangesTime.Ticks, newLastGetChangesTime.Ticks);
		settings.LastUseTime = newLastUseTime;
		settings.LastGetChangesTime = newLastGetChangesTime;
		settings.Update();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(889694u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, LogPrefix + "Finished, Updated LastGetChanges={1}, Updated LastConfigUse={2}", base.SearchApplication.DisplayName, settings.LastGetChangesTime, settings.LastUseTime);
	}

	private bool IsCompilationNeeded(QueryClassificationDictionaryUpdateSettings settings, out DateTime newLastUseTime, out DateTime newLastGetChangesTime)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1355908u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Connecting to MMA...");
		MetadataWebServiceApplicationProxy proxy = base.SearchApplication.FindDefaultMMAProxy();
		newLastGetChangesTime = DateTime.UtcNow;
		TaxonomyDictionariesForUpdateCheck taxonomyDictionariesForUpdateCheck = GetTaxonomyDictionariesForUpdateCheck();
		newLastUseTime = taxonomyDictionariesForUpdateCheck.LastUseTime;
		if (newLastUseTime > settings.LastUseTime)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1355875u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Detected changes in configuration at {0}. Compilation is needed.", taxonomyDictionariesForUpdateCheck.LastUseTime);
			return true;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1355904u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "No changes in configuration.");
		if (settings.LastGetChangesTime == DateTime.MinValue)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1355905u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "No successful completion has yet persisted. Compilation is needed.");
			return true;
		}
		bool flag = HadChangesInTaxonomy(proxy, settings, taxonomyDictionariesForUpdateCheck);
		if (flag)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1355906u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Detected changes in taxonomy. Compilation is needed.");
		}
		else
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1355907u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "No changes in taxonomy. Compilation is NOT needed.");
		}
		return flag;
	}

	private bool HadChangesInTaxonomy(MetadataWebServiceApplicationProxy proxy, QueryClassificationDictionaryUpdateSettings settings, TaxonomyDictionariesForUpdateCheck taxonomyDictionaries)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1355909u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Asking {0} for termsets changed since {1}...", proxy.Name, settings.LastGetChangesTime);
		DataAccessManager dataAccessManager = new DataAccessManager(proxy, Guid.Empty);
		if (!proxy.GetIsServiceDataMapEnabled())
		{
			List<DataAccessManager.TermSetChange> changedTermSets = dataAccessManager.GetChangedTermSets(settings.LastGetChangesTime, null, null);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1355910u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Received {0} records. Intersecting with termsets used for query classification...", changedTermSets.Count);
			return taxonomyDictionaries.ContainsAnyTermSetChange(changedTermSets);
		}
		bool foundChanges = false;
		SearchServiceApplication.ExecuteForEachTaxonomyDatabase(proxy, delegate(Guid databaseId)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7353440u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Querying database '{0}' for changed term sets since {1}", databaseId, settings.LastGetChangesTime);
			List<DataAccessManager.TermSetChange> changedTermSetsForDatabase = dataAccessManager.GetChangedTermSetsForDatabase(databaseId, settings.LastGetChangesTime, null, null);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7353441u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Found {0} changed term sets in database '{1}'", changedTermSetsForDatabase.Count, databaseId);
			foundChanges = taxonomyDictionaries.ContainsAnyTermSetChange(changedTermSetsForDatabase);
			if (foundChanges)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7353442u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Found at least one changed query classification dictionary term sets in database {0}", databaseId);
			}
			else
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7353443u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "No changed query classification dictionary term sets in database {0}", databaseId);
			}
			return !foundChanges;
		});
		return foundChanges;
	}

	private TaxonomyDictionariesForUpdateCheck GetTaxonomyDictionariesForUpdateCheck()
	{
		TaxonomyDictionariesForUpdateCheck taxonomyDictionariesForUpdateCheck = new TaxonomyDictionariesForUpdateCheck();
		using SqlCommand sqlCommand = new SqlCommand("proc_MSS_GetTaxonomyDictionariesForUpdateCheck");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@LastUseTime", SqlDbType.DateTime).Direction = ParameterDirection.Output;
		using (SqlDataReader sqlDataReader = base.SearchApplication.SearchSettingsStoreSqlSession.ExecuteReader(sqlCommand))
		{
			while (sqlDataReader.Read())
			{
				if (sqlDataReader.IsDBNull(0))
				{
					taxonomyDictionariesForUpdateCheck.AddSharedTermSet(sqlDataReader.GetGuid(1));
				}
				else
				{
					taxonomyDictionariesForUpdateCheck.AddTermSet(sqlDataReader.GetGuid(0), sqlDataReader.GetGuid(1));
				}
			}
		}
		taxonomyDictionariesForUpdateCheck.LastUseTime = Convert.ToDateTime(sqlCommand.Parameters["@LastUseTime"].Value);
		return taxonomyDictionariesForUpdateCheck;
	}

	private void DoExecute(CtsConnection connection)
	{
		string searchSettingsDatabaseConnectionString = base.SearchApplication.SearchSettingsDatabaseConnectionString;
		string value = applicationId.ToString();
		IDictionary<string, string> dictionary = new Dictionary<string, string>();
		dictionary["SearchServiceApplicationId"] = value;
		dictionary["ConnectionString"] = searchSettingsDatabaseConnectionString;
		dictionary["InjectSystemInfoOperators"] = "false";
		dictionary["Correlation"] = Guid.NewGuid().ToString();
		FlowExecutionInfo flowExecutionInfo = connection.StartFlow("Microsoft.QueryClassificationDictionaryCompilationFlow", dictionary);
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(flowExecutionInfo, "info");
		Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentStarted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary["Correlation"], applicationId, "QueryClassificationDictionary", string.Empty, flowExecutionInfo.FlowIdentifier, "Microsoft.QueryClassificationDictionaryCompilationFlow");
		while (flowExecutionInfo.State == EvaluationState.Running)
		{
			Thread.Sleep(100);
			flowExecutionInfo = connection.GetFlowStatus();
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(flowExecutionInfo, "info");
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(889697u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "QueryClassificationDictionaryUpdateTimerJob: Flow evaluation finished in state '{0}'.", flowExecutionInfo.State);
		if (flowExecutionInfo.State != EvaluationState.Completed)
		{
			string @string = string.Format(CultureInfo.InvariantCulture, "Deployment (flow:{0}) for dictionary {1} did not complete successfully. Flow execution state was: {2}", new object[3]
			{
				"Microsoft.QueryClassificationDictionaryCompilationFlow",
				string.Empty,
				flowExecutionInfo.State
			});
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary["Correlation"], applicationId, "QueryClassificationDictionary", Components.FlowExecution.ToString(), @string);
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_Format_FlowFailed), new object[2]
			{
				"Microsoft.QueryClassificationDictionaryCompilationFlow",
				dictionary["Correlation"]
			}));
		}
		Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentCompleted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary["Correlation"], applicationId, "QueryClassificationDictionary", string.Empty, flowExecutionInfo.FlowIdentifier, "Microsoft.QueryClassificationDictionaryCompilationFlow");
		UpdateProgress(100);
	}

	protected override void SetSchedule()
	{
		base.Schedule = SPSchedule.FromString("every 30 minutes between 0 and 59");
		Update(ensure: true);
	}

	public static void EnsureJob(SearchServiceApplication application)
	{
		Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.EnsureSearchTimerJob(application, GetJobName(application), () => new Microsoft.Office.Server.Search.Administration.QueryClassificationDictionaryUpdateTimerJobDefinition(application));
	}

	protected override void ReportError(string message, string stackTrace)
	{
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(889698u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Query Classification Dictionary Update timer job has failed. Timer job name: '{0}'. Error message: {1} Stack trace: {2}", base.Name, message, stackTrace);
	}
}
