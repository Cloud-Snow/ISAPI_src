using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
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

[Guid("8FA77266-F2DA-4133-8379-1D1B40726FCF")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class CustomDictionaryDeploymentJobDefinition : Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase
{
	[Guid("861631F5-B97F-4EFD-90BC-C97F30CF3FF4")]
	internal class PersistedCustomDictionaryDeploymentSettings : SPPersistedObject
	{
		[Persisted]
		private long lastCheckedAsTicks;

		internal static readonly DateTime InitialLastChecked = new DateTime(1754, 1, 1, 0, 0, 0, DateTimeKind.Utc);

		public DateTime LastChecked
		{
			get
			{
				DateTime result = new DateTime(lastCheckedAsTicks);
				if (lastCheckedAsTicks == 0)
				{
					return InitialLastChecked;
				}
				return result;
			}
			set
			{
				lastCheckedAsTicks = value.Ticks;
			}
		}

		public PersistedCustomDictionaryDeploymentSettings()
		{
		}

		public PersistedCustomDictionaryDeploymentSettings(string name, SPPersistedObject parent, Guid id)
			: base(name, parent, id)
		{
		}
	}

	internal const string FlowName = "Microsoft.CustomDictionaryDeployment";

	private static readonly string JobName = Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.CustomDictionaryDeploymentJobDefinition_Title);

	private static readonly TimeSpan PollingInterval = TimeSpan.FromMilliseconds(500.0);

	private static readonly TimeSpan MaxFlowExecutionTime = new TimeSpan(1, 0, 0);

	private static readonly IDictionary<string, string> termSetIdToDictionaryName = new Dictionary<string, string>
	{
		{ "c866ca65-f095-4a16-9249-028d500f7703", "Microsoft.UserDictionaries.EntityExtraction.Companies.Inclusions" },
		{ "d41a92ec-33dc-4720-bd03-3a00287653e4", "Microsoft.UserDictionaries.EntityExtraction.Companies.Exclusions" },
		{ "22035077-2e30-450f-99ac-889a3bec24d8", "Microsoft.UserDictionaries.Spellcheck.Inclusions" },
		{ "190a2c19-cb43-4b06-b5bb-db50945aefbf", "Microsoft.UserDictionaries.Spellcheck.DontSuggest" }
	};

	public override string DisplayName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CustomDictionaryDeploymentJobDefinition_Title);

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CustomDictionaryDeploymentJobDefinition_Description);

	public CustomDictionaryDeploymentJobDefinition()
	{
	}

	public CustomDictionaryDeploymentJobDefinition(SearchServiceApplication application)
		: base(GetJobName(application), GetJobTitle(application), application, Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.GetServer(application))
	{
	}

	public static Microsoft.Office.Server.Search.Administration.CustomDictionaryDeploymentJobDefinition GetJob(SearchServiceApplication application)
	{
		return Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.GetJob<Microsoft.Office.Server.Search.Administration.CustomDictionaryDeploymentJobDefinition>(GetJobName(application));
	}

	private static string GetJobName(SPPersistedObject application)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0} for Search Application {1}.", new object[2] { JobName, application.Id });
	}

	private static string GetJobTitle(SPPersistedObject application)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0} for Search Application {1}.", new object[2] { JobName, application.DisplayName });
	}

	protected override void SetSchedule()
	{
		base.Schedule = new SPMinuteSchedule
		{
			Interval = 10,
			BeginSecond = 0,
			EndSecond = 59
		};
	}

	public override void Delete()
	{
		PersistedCustomDictionaryDeploymentSettings child = base.SearchApplication.GetChild<PersistedCustomDictionaryDeploymentSettings>(base.Name);
		if (child != null)
		{
			child.Delete();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2409300u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Deleted persisted settings for the timer job CustomDictionaryDeploymentJobDefinition.");
		}
		base.Delete();
	}

	protected override void ExecuteTimerJob()
	{
		//IL_0276: Unknown result type (might be due to invalid IL or missing references)
		//IL_027c: Expected O, but got Unknown
		if (base.SearchApplication == null)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(927632u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "CustomDictionaryDeploymentJobDefinition: Search application with ID='{0}' wasn't found.", applicationId);
			return;
		}
		if (base.SearchApplication.Status != SPObjectStatus.Online)
		{
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.CustomDictionaryDeployment", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), "Search application status is not online.");
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentTimerJobFailedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.CustomDictionaryDeployment", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), "Search application status is not online.");
			return;
		}
		if (base.SearchApplication.IsPaused() != 0)
		{
			if (base.SearchApplication.IsPaused() != 2)
			{
				Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.CustomDictionaryDeployment", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), "Search application status is paused.");
				Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentTimerJobFailedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.CustomDictionaryDeployment", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), "Search application status is paused.");
				return;
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2409301u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "{0}: Search application is in backup/restore state.", JobName);
		}
		SPObjectStatus managedMetaDataServiceStatus = base.SearchApplication.GetManagedMetaDataServiceStatus();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1622498u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Custom Dictionary Deployment timer job: Managed Metadata Service status: {0}.", managedMetaDataServiceStatus);
		if (managedMetaDataServiceStatus != SPObjectStatus.Online)
		{
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.CustomDictionaryDeployment", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), (managedMetaDataServiceStatus == SPObjectStatus.Disabled) ? "Quitting timer job since Managed Metadata Service has not been provisioned or started" : string.Format(CultureInfo.CurrentCulture, "Quitting timer job since Managed Metadata Service has a status of :{0}", new object[1] { managedMetaDataServiceStatus }));
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentTimerJobFailedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.CustomDictionaryDeployment", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), (managedMetaDataServiceStatus == SPObjectStatus.Disabled) ? "Quitting timer job since Managed Metadata Service has not been provisioned or started" : string.Format(CultureInfo.CurrentCulture, "Quitting timer job since Managed Metadata Service has a status of :{0}", new object[1] { managedMetaDataServiceStatus }));
			return;
		}
		if (!base.SearchApplication.GetTermStoreAvailability())
		{
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.CustomDictionaryDeployment", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), "Quitting timer job since TermStore is not online.");
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentTimerJobFailedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.CustomDictionaryDeployment", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), "Quitting timer job since TermStore is not online.");
			return;
		}
		Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentTimerJobStarted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId);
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
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.CustomDictionaryDeployment", Microsoft.Office.Server.Diagnostics.ULS.CorrelationGetVisibleID(), ex.ToString());
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentTimerJobFailedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.CustomDictionaryDeployment", Microsoft.Office.Server.Diagnostics.ULS.CorrelationGetVisibleID(), ex.ToString());
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_Format_FlowFailed), new object[2]
			{
				"Microsoft.CustomDictionaryDeployment",
				Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID()
			}));
		}
		Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentTimerJobCompleted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId);
	}

	private void DoExecute(CtsConnection connection)
	{
		DateTime utcNow = DateTime.UtcNow;
		PersistedCustomDictionaryDeploymentSettings settings = GetSettings();
		IDictionary<string, string> dictionary = new Dictionary<string, string>();
		dictionary["SearchServiceApplicationId"] = applicationId.ToString();
		dictionary["InjectSystemInfoOperators"] = "false";
		int num = 0;
		IEnumerable<string> source;
		if (settings.LastChecked == PersistedCustomDictionaryDeploymentSettings.InitialLastChecked)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(4823248u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "CustomDictionaryDeployment: Bootstrapping custom dictionaries by compiling all dictionaries.");
			source = termSetIdToDictionaryName.Keys;
		}
		else
		{
			source = GetChangedDictionaryTermSetIds(settings.LastChecked);
		}
		IList<string> list = source.ToList();
		int num2 = list.Count();
		if (Microsoft.Office.Server.Diagnostics.ULS.ShouldTrace(Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose))
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2365593u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "CustomDictionaryDeployment: {0} changed term sets detected since {1}, out of which {2} are unique.", source.Count(), settings.LastChecked, num2);
		}
		foreach (string item in list)
		{
			string text = (dictionary["TermSetId"] = item);
			dictionary["DictionaryName"] = termSetIdToDictionaryName[text];
			dictionary["InjectSystemInfoOperators"] = "false";
			dictionary["Correlation"] = Guid.NewGuid().ToString();
			dictionary["TransformationType"] = (IsQscDictionary(text) ? "UnicodeTransformationsAndLowercase" : "UnicodeTransformations");
			FlowExecutionInfo flowExecutionInfo = connection.StartFlow("Microsoft.CustomDictionaryDeployment", dictionary);
			if (flowExecutionInfo == null)
			{
				string text2 = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_CouldNotStartDeploymentFlow);
				Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary["Correlation"], applicationId, dictionary["DictionaryName"], Components.FlowExecution.ToString(), text2);
				Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentFailedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary["Correlation"], applicationId, dictionary["DictionaryName"], Components.FlowExecution.ToString(), text2);
				throw new ArgumentException(text2);
			}
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentStarted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary["Correlation"], applicationId, dictionary["DictionaryName"], text, flowExecutionInfo.FlowIdentifier, "Microsoft.CustomDictionaryDeployment");
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentStartedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary["Correlation"], applicationId, dictionary["DictionaryName"], text, flowExecutionInfo.FlowIdentifier, "Microsoft.CustomDictionaryDeployment");
			Microsoft.Ceres.Diagnostics.ULS.PerfmonInstanceIncrement(PerformanceCounters.PerfCounterInstance, Microsoft.Ceres.Diagnostics.PCID.DictionaryDeploymentRuns, 1L);
			DateTime utcNow2 = DateTime.UtcNow;
			while (flowExecutionInfo.State == EvaluationState.Running)
			{
				TimeSpan timeSpan = DateTime.UtcNow - utcNow2;
				if (timeSpan > MaxFlowExecutionTime)
				{
					string text3 = string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_Format_FlowExceededMaximumProcessingTime), new object[2] { flowExecutionInfo.Name, MaxFlowExecutionTime });
					text3 = ((!connection.AbortFlow(flowExecutionInfo)) ? (text3 + string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_Format_FailedToStopFlow), new object[1] { flowExecutionInfo.FlowIdentifier })) : (text3 + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_FlowAborted)));
					Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary["Correlation"], applicationId, dictionary["DictionaryName"], Components.FlowExecution.ToString(), text3);
					Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentFailedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary["Correlation"], applicationId, dictionary["DictionaryName"], Components.FlowExecution.ToString(), text3);
					throw new InvalidOperationException(text3);
				}
				Thread.Sleep(PollingInterval);
				flowExecutionInfo = connection.GetFlowStatus();
				Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(flowExecutionInfo, "info");
			}
			UpdateProgress(++num * 100 / num2);
			if (flowExecutionInfo.State != EvaluationState.Completed)
			{
				string @string = string.Format(CultureInfo.InvariantCulture, "Deployment (flow:{0}) for custom dictionary {1} did not complete successfully. Flow execution state was: {2}. Failure: {3}, Cause: {4}.", "Microsoft.CustomDictionaryDeployment", text, flowExecutionInfo.State, flowExecutionInfo.FailMessage, flowExecutionInfo.FailCause);
				Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary["Correlation"], applicationId, dictionary["DictionaryName"], Components.FlowExecution.ToString(), @string);
				Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentFailedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary["Correlation"], applicationId, dictionary["DictionaryName"], Components.FlowExecution.ToString(), @string);
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_Format_FlowFailed), new object[2]
				{
					"Microsoft.CustomDictionaryDeployment",
					dictionary["Correlation"]
				}));
			}
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentCompleted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary["Correlation"], applicationId, dictionary["DictionaryName"], text, flowExecutionInfo.FlowIdentifier, "Microsoft.CustomDictionaryDeployment");
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentCompletedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary["Correlation"], applicationId, dictionary["DictionaryName"], text, flowExecutionInfo.FlowIdentifier, "Microsoft.CustomDictionaryDeployment");
		}
		settings.LastChecked = utcNow;
		settings.Update();
		UpdateProgress(100);
	}

	public static void EnsureJob(SearchServiceApplication application)
	{
		Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.EnsureSearchTimerJob(application, JobName, () => new Microsoft.Office.Server.Search.Administration.CustomDictionaryDeploymentJobDefinition(application));
	}

	private IEnumerable<string> GetChangedDictionaryTermSetIds(DateTime lastChecked)
	{
		MetadataWebServiceApplicationProxy proxy = base.SearchApplication.FindDefaultMMAProxy();
		IEnumerable<Guid> changedTermSetsWithCustomProperty = GetChangedTermSetsWithCustomProperty(proxy, GetSqlSafeTimeStamp(lastChecked), "IsCustomDictionary", "true");
		return changedTermSetsWithCustomProperty.Select((Guid id) => id.ToString());
	}

	internal IEnumerable<Guid> GetChangedTermSetsWithCustomProperty(MetadataWebServiceApplicationProxy proxy, DateTime sinceTime, string propertyName, string propertyValue)
	{
		DataAccessManager dataAccessManager = new DataAccessManager(proxy, Guid.Empty);
		List<Guid> termSetIdsToFind = termSetIdToDictionaryName.Keys.Select((string key) => new Guid(key)).ToList();
		if (!proxy.GetIsServiceDataMapEnabled())
		{
			List<DataAccessManager.TermSetChange> changedTermSets = dataAccessManager.GetChangedTermSets(sinceTime, propertyName, propertyValue);
			return changedTermSets.Select((DataAccessManager.TermSetChange termSet) => termSet.TermSetId).Distinct().Intersect(termSetIdsToFind);
		}
		List<Guid> termSetIds = new List<Guid>();
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7353438u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Looking for changes in {0} term sets since {1} with property name '{2}' and value '{3}'", termSetIdsToFind.Count, sinceTime, propertyName, propertyValue);
		SearchServiceApplication.ExecuteForEachTaxonomyDatabase(proxy, delegate(Guid databaseId)
		{
			List<DataAccessManager.TermSetChange> changedTermSetsForDatabase = dataAccessManager.GetChangedTermSetsForDatabase(databaseId, sinceTime, propertyName, propertyValue);
			List<Guid> list = changedTermSetsForDatabase.Select((DataAccessManager.TermSetChange change) => change.TermSetId).Distinct().Intersect(termSetIdsToFind)
				.Except(termSetIds)
				.ToList();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(7353439u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "Found {0} changed term sets matching the given filter in content database '{1}'", list.Count, databaseId);
			list.ForEach(delegate(Guid id)
			{
				termSetIds.Add(id);
				termSetIdsToFind.Remove(id);
			});
			return termSetIdsToFind.Count > 0;
		});
		return termSetIds;
	}

	private static bool IsQscDictionary(string termSetId)
	{
		List<string> list = new List<string>();
		list.Add("22035077-2e30-450f-99ac-889a3bec24d8");
		list.Add("190a2c19-cb43-4b06-b5bb-db50945aefbf");
		List<string> list2 = list;
		return list2.Contains(termSetId);
	}

	private static DateTime GetSqlSafeTimeStamp(DateTime lastChecked)
	{
		if (1754 > lastChecked.Year)
		{
			return new DateTime(1754, 1, 1, 0, 0, 0, DateTimeKind.Utc);
		}
		return lastChecked;
	}

	private PersistedCustomDictionaryDeploymentSettings GetSettings()
	{
		try
		{
			PersistedCustomDictionaryDeploymentSettings persistedCustomDictionaryDeploymentSettings = base.SearchApplication.GetChild<PersistedCustomDictionaryDeploymentSettings>(base.Name);
			if (persistedCustomDictionaryDeploymentSettings == null)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(927641u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Could not retrieve existing custom dictionary deployment settings, trying to create ...");
				persistedCustomDictionaryDeploymentSettings = new PersistedCustomDictionaryDeploymentSettings(base.Name, base.SearchApplication, Guid.NewGuid());
				persistedCustomDictionaryDeploymentSettings.Update();
			}
			else
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(927642u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Found settings: Dictionaries last checked for changes {0}", persistedCustomDictionaryDeploymentSettings.LastChecked);
			}
			return persistedCustomDictionaryDeploymentSettings;
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(927643u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "Failed to create persisted custom dictionary deployment settings: {0}", ex);
			throw;
		}
	}
}
