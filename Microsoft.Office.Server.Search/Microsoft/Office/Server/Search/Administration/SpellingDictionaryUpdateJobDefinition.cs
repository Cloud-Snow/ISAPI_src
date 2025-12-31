using System;
using System.Collections.Generic;
using System.Globalization;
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

namespace Microsoft.Office.Server.Search.Administration;

[Guid("47F68B2A-1145-42F5-99D3-D018D13F853E")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SpellingDictionaryUpdateJobDefinition : Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase
{
	private const int WaitForFlowSleepTime = 10000;

	private const string DictionaryName = "Microsoft.System_Dictionaries_Spellcheck_align";

	internal const string FlowName = "Microsoft.ContentAlignmentFlow";

	private static readonly string JobName = Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.SpellingDictionaryUpdateJobDefinition_Title);

	private TimeSpan MaxFlowExecutionTime { get; set; }

	public override string DisplayName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SpellingDictionaryUpdateJobDefinition_Title);

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SpellingDictionaryUpdateJobDefinition_Description);

	public SpellingDictionaryUpdateJobDefinition()
	{
	}

	public SpellingDictionaryUpdateJobDefinition(SearchServiceApplication application)
		: base(GetJobName(application), GetJobTitle(application), application, Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.GetServer(application), SPJobLockType.Job)
	{
	}

	public static Microsoft.Office.Server.Search.Administration.SpellingDictionaryUpdateJobDefinition GetJob(SearchServiceApplication application)
	{
		return Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.GetJob<Microsoft.Office.Server.Search.Administration.SpellingDictionaryUpdateJobDefinition>(GetJobName(application));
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
		base.Schedule = new SPDailySchedule
		{
			BeginHour = 1,
			BeginMinute = 0,
			EndHour = 3,
			EndMinute = 30
		};
	}

	internal static void EnsureJob(SearchServiceApplication application)
	{
		Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.EnsureSearchTimerJob(application, JobName, () => new Microsoft.Office.Server.Search.Administration.SpellingDictionaryUpdateJobDefinition(application));
	}

	public override void Provision()
	{
		Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsSpellingDictionaryUpdateTimerJobStatusChanged.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, "provisioned");
		base.Provision();
	}

	public override void Unprovision()
	{
		Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsSpellingDictionaryUpdateTimerJobStatusChanged.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, "unprovisioned");
		base.Unprovision();
	}

	public override void Delete()
	{
		Microsoft.Office.Server.Search.Administration.PersistedSpellingDictionaryUpdateSettings child = base.SearchApplication.GetChild<Microsoft.Office.Server.Search.Administration.PersistedSpellingDictionaryUpdateSettings>(base.Name);
		if (child != null)
		{
			child.Delete();
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2409308u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Deleted persisted settings for the timer job SpellingDictionaryUpdateJobDefinition.");
		}
		base.Delete();
	}

	protected override void ExecuteTimerJob()
	{
		//IL_0376: Unknown result type (might be due to invalid IL or missing references)
		//IL_037d: Expected O, but got Unknown
		if (base.SearchApplication == null)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1393041u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "{0}: Search application with ID='{1}' wasn't found.", JobName, applicationId);
			return;
		}
		if (base.SearchApplication.Status != SPObjectStatus.Online)
		{
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsSpellingDictionaryUpdateTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.ContentAlignmentFlow", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), "Search application status is not online.");
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsSpellingDictionaryUpdateTimerJobFailedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.ContentAlignmentFlow", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), "Search application status is not online.");
			return;
		}
		if (base.SearchApplication.IsPaused() != 0)
		{
			if (base.SearchApplication.IsPaused() != 2)
			{
				Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsSpellingDictionaryUpdateTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.ContentAlignmentFlow", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), "Search application status is paused.");
				Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsSpellingDictionaryUpdateTimerJobFailedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.ContentAlignmentFlow", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), "Search application status is paused.");
				return;
			}
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1393044u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "{0}: Search application is in backup/restore state.", JobName);
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1393045u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "{0}: Started for SearchApplication '{1}'.", JobName, base.SearchApplication.DisplayName);
		Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsSpellingDictionaryUpdateTimerJobStarted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId);
		LinguisticComponentsStatusProperties linguisticComponentsStatusProperties = new LinguisticComponentsStatusProperties(base.SearchApplication);
		if (linguisticComponentsStatusProperties.FailedToRetrieve)
		{
			string text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LinguisticComponentsStatusProperties_FailedToRetrieveProperties);
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsSpellingDictionaryUpdateTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.ContentAlignmentFlow", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), text);
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsSpellingDictionaryUpdateTimerJobFailedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.ContentAlignmentFlow", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), text);
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SpellingDictionaryUpdateJobDefinition_Format_FailedToRetrieveProperties), new object[2]
			{
				text,
				Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID()
			}));
		}
		if (!linguisticComponentsStatusProperties.QuerySpellingEnabled)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2101703u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "{0}: Query spelling correction is not enabled in LinguisticComponentsStatusProperties (value: {1}), not running flow.", JobName, linguisticComponentsStatusProperties.QuerySpellingEnabled);
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsSpellingDictionaryUpdateTimerJobCompleted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId);
			return;
		}
		QuerySpellingCorrectionProperties querySpellingCorrectionProperties = new QuerySpellingCorrectionProperties(base.SearchApplication);
		if (querySpellingCorrectionProperties.FailedToRetrieve)
		{
			string text2 = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QuerySpellingCorrectionProperties_FailedToRetrieveProperties);
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsSpellingDictionaryUpdateTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.ContentAlignmentFlow", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), text2);
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsSpellingDictionaryUpdateTimerJobFailedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.ContentAlignmentFlow", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), text2);
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SpellingDictionaryUpdateJobDefinition_Format_FailedToRetrieveProperties), new object[2]
			{
				text2,
				Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID()
			}));
		}
		if (!querySpellingCorrectionProperties.ContentAlignmentEnabled)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1626247u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "{0}: Content alignment is not enabled in QuerySpellingCorrectionProperties (value: {1}), not running flow.", JobName, querySpellingCorrectionProperties.ContentAlignmentEnabled);
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsSpellingDictionaryUpdateTimerJobCompleted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId);
			return;
		}
		MaxFlowExecutionTime = querySpellingCorrectionProperties.MaxProcessingTime;
		try
		{
			using SystemClient systemClient = base.SearchApplication.GetSystemClient();
			CtsConnection val = new CtsConnection(systemClient);
			try
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1439173u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "{0}: Connected to client", JobName);
				RunFlow(val, querySpellingCorrectionProperties);
			}
			finally
			{
				((IDisposable)val)?.Dispose();
			}
		}
		catch (Exception ex)
		{
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsSpellingDictionaryUpdateTimerJobFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.ContentAlignmentFlow", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), ex.ToString());
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsSpellingDictionaryUpdateTimerJobFailedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId, "Microsoft.ContentAlignmentFlow", Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID(), ex.ToString());
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_Format_FlowFailed), new object[2]
			{
				"Microsoft.ContentAlignmentFlow",
				Microsoft.Ceres.Diagnostics.ULS.CorrelationGetVisibleID()
			}));
		}
		Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsSpellingDictionaryUpdateTimerJobCompleted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, applicationId);
	}

	private void RunFlow(CtsConnection connection, QuerySpellingCorrectionProperties properties)
	{
		Microsoft.Office.Server.Search.Administration.PersistedSpellingDictionaryUpdateSettings settings = GetSettings();
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		dictionary.Add("InjectSystemInfoOperators", "false");
		dictionary.Add("InjectEventOperators", "false");
		dictionary.Add("Correlation", Guid.NewGuid().ToString());
		dictionary.Add("Transformation", properties.DiacriticsInSuggestionsEnabled ? "UnicodeTransformationsAndLowercase" : "UnicodeTransformationsAndLowercaseDiacriticsRemove");
		Dictionary<string, string> dictionary2 = dictionary;
		FlowExecutionInfo flowExecutionInfo = connection.StartFlow("Microsoft.ContentAlignmentFlow", (IDictionary<string, string>)dictionary2);
		if (flowExecutionInfo == null)
		{
			string text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_CouldNotStartDeploymentFlow);
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary2["Correlation"], applicationId, "Microsoft.System_Dictionaries_Spellcheck_align", Components.FlowExecution.ToString(), text);
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentFailedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary2["Correlation"], applicationId, "Microsoft.System_Dictionaries_Spellcheck_align", Components.FlowExecution.ToString(), text);
			throw new ArgumentException(text);
		}
		Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentStarted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary2["Correlation"], applicationId, "Microsoft.System_Dictionaries_Spellcheck_align", string.Empty, flowExecutionInfo.FlowIdentifier, "Microsoft.ContentAlignmentFlow");
		Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentStartedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary2["Correlation"], applicationId, "Microsoft.System_Dictionaries_Spellcheck_align", string.Empty, flowExecutionInfo.FlowIdentifier, "Microsoft.ContentAlignmentFlow");
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1393047u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "{0}: Flow execution started; last runtime: {1}", JobName, settings.LastRunTime);
		DateTime utcNow = DateTime.UtcNow;
		while (flowExecutionInfo.State == EvaluationState.Running)
		{
			if (DateTime.UtcNow - utcNow > MaxFlowExecutionTime)
			{
				string text2 = string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_Format_FlowExceededMaximumProcessingTime), new object[2] { flowExecutionInfo.Name, MaxFlowExecutionTime });
				text2 = ((!connection.AbortFlow(flowExecutionInfo)) ? (text2 + string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_Format_FailedToStopFlow), new object[1] { flowExecutionInfo.FlowIdentifier })) : (text2 + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_FlowAborted)));
				Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary2["Correlation"], applicationId, "Microsoft.System_Dictionaries_Spellcheck_align", Components.FlowExecution.ToString(), text2);
				Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentFailedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary2["Correlation"], applicationId, "Microsoft.System_Dictionaries_Spellcheck_align", Components.FlowExecution.ToString(), text2);
				throw new InvalidOperationException(text2);
			}
			Thread.Sleep(10000);
			flowExecutionInfo = connection.GetFlowStatus(true);
			int progressInfo = GetProgressInfo(settings, utcNow);
			if (progressInfo < 100)
			{
				UpdateProgress(progressInfo);
			}
		}
		if (flowExecutionInfo.State != EvaluationState.Completed)
		{
			string @string = string.Format(CultureInfo.InvariantCulture, "Spelling dictionary update failed with flow status: {0}. Failure: {1}, Cause: {2}.", new object[3] { flowExecutionInfo.State, flowExecutionInfo.FailMessage, flowExecutionInfo.FailCause });
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary2["Correlation"], applicationId, "Microsoft.System_Dictionaries_Spellcheck_align", Components.FlowExecution.ToString(), @string);
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentFailedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary2["Correlation"], applicationId, "Microsoft.System_Dictionaries_Spellcheck_align", Components.FlowExecution.ToString(), @string);
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_Format_FlowFailed), new object[2]
			{
				"Microsoft.ContentAlignmentFlow",
				dictionary2["Correlation"]
			}));
		}
		Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentCompleted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary2["Correlation"], applicationId, "Microsoft.System_Dictionaries_Spellcheck_align", string.Empty, flowExecutionInfo.FlowIdentifier, "Microsoft.ContentAlignmentFlow");
		Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentCompletedMonitoring.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, dictionary2["Correlation"], applicationId, "Microsoft.System_Dictionaries_Spellcheck_align", string.Empty, flowExecutionInfo.FlowIdentifier, "Microsoft.ContentAlignmentFlow");
		UpdateProgress(100);
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1393048u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "{0}: Flow execution finished with status {1} at {2}, duration was: {3}", JobName, flowExecutionInfo.State, flowExecutionInfo.StopTime, flowExecutionInfo.StopTime - flowExecutionInfo.StartTime);
		TimeSpan? timeSpan = flowExecutionInfo.StopTime - flowExecutionInfo.StartTime;
		if (timeSpan.HasValue)
		{
			settings.LastRunTime = timeSpan.Value.TotalMilliseconds;
			settings.Update();
			long num = (long)Math.Round(settings.LastRunTime / 1000.0);
			long value = 0L;
			long value2 = 0L;
			using (Microsoft.Ceres.Diagnostics.ULSPerfmonQuery uLSPerfmonQuery = Microsoft.Ceres.Diagnostics.ULSPerfmonQuery.OpenQuery(Microsoft.Ceres.Diagnostics.PCID.QuerySpellingDictionaryUpdateDuration, PerformanceCounters.PerfCounterInstance))
			{
				uLSPerfmonQuery?.GetLongValue(out value);
			}
			using (Microsoft.Ceres.Diagnostics.ULSPerfmonQuery uLSPerfmonQuery2 = Microsoft.Ceres.Diagnostics.ULSPerfmonQuery.OpenQuery(Microsoft.Ceres.Diagnostics.PCID.QuerySpellingDictionaryUpdates, PerformanceCounters.PerfCounterInstance))
			{
				uLSPerfmonQuery2?.GetLongValue(out value2);
			}
			long num2 = (value * value2 + num) / (value2 + 1);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(2101704u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "{0}: Updating average runtime in seconds: Old value = {1}, last runtime = {2}, new value = {3}", JobName, value, num, num2);
			Microsoft.Ceres.Diagnostics.ULS.PerfmonInstanceSet(PerformanceCounters.PerfCounterInstance, Microsoft.Ceres.Diagnostics.PCID.QuerySpellingDictionaryUpdateDuration, num2);
			Microsoft.Ceres.Diagnostics.ULS.PerfmonInstanceIncrement(PerformanceCounters.PerfCounterInstance, Microsoft.Ceres.Diagnostics.PCID.QuerySpellingDictionaryUpdates, 1L);
		}
	}

	private static int GetProgressInfo(Microsoft.Office.Server.Search.Administration.PersistedSpellingDictionaryUpdateSettings persistedSettings, DateTime startTime)
	{
		if (persistedSettings.LastRunTime > 0.0)
		{
			int num = (int)Math.Round((DateTime.UtcNow - startTime).TotalMilliseconds / persistedSettings.LastRunTime * 100.0);
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1393049u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, "{0}: Waiting for flow to finish; progress: {1}", JobName, num);
			return num;
		}
		return 50;
	}

	private Microsoft.Office.Server.Search.Administration.PersistedSpellingDictionaryUpdateSettings GetSettings()
	{
		try
		{
			Microsoft.Office.Server.Search.Administration.PersistedSpellingDictionaryUpdateSettings persistedSpellingDictionaryUpdateSettings = base.SearchApplication.GetChild<Microsoft.Office.Server.Search.Administration.PersistedSpellingDictionaryUpdateSettings>(JobName);
			if (persistedSpellingDictionaryUpdateSettings == null)
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1393050u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "{0}: Could not retrieve existing settings, trying to create ...", JobName);
				persistedSpellingDictionaryUpdateSettings = new Microsoft.Office.Server.Search.Administration.PersistedSpellingDictionaryUpdateSettings(JobName, base.SearchApplication, Guid.NewGuid());
				persistedSpellingDictionaryUpdateSettings.Update();
			}
			else
			{
				Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1393051u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "{0}: Found settings; last run time: {1}", JobName, persistedSpellingDictionaryUpdateSettings.LastRunTime);
			}
			return persistedSpellingDictionaryUpdateSettings;
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1393052u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "{0}: Failed to create persisted spelling dictionary update settings: {1}", JobName, ex);
			throw;
		}
	}
}
