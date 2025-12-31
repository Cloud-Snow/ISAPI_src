using System;
using System.Collections.Generic;
using System.Globalization;
using System.Threading;
using Microsoft.Ceres.ContentEngine.ComponentClient;
using Microsoft.Ceres.ContentEngine.Services.ContentIntegrationEngine;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.Evaluation.Services;
using Microsoft.Ceres.NlpBase.Diagnostics;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.lib.OM.Administration;

internal class QueryLogsQuerySuggestionProvider : Microsoft.Office.Server.Search.Administration.IQuerySuggestionProvider
{
	private const string FlowName = "Microsoft.QuerySuggestionsQueryLogsFlow";

	private const string DictionaryName = "Microsoft.QuerySuggestions.QueryLogs";

	private IDictionary<string, string> parameters = new Dictionary<string, string>();

	private SearchServiceApplication searchServiceApplication;

	private static readonly TimeSpan MaxFlowExecutionTime = new TimeSpan(1, 0, 0);

	private static readonly TimeSpan PollingInterval = TimeSpan.FromMilliseconds(500.0);

	private bool isConfigured;

	private FlowExecutionInfo lastExecutionInfo;

	public bool Enabled { get; set; }

	public string GetFlowName()
	{
		return "Microsoft.QuerySuggestionsQueryLogsFlow";
	}

	public string GetDictionaryName()
	{
		return "Microsoft.QuerySuggestions.QueryLogs";
	}

	public FlowExecutionInfo GetLastExecutionInfo()
	{
		return lastExecutionInfo;
	}

	public void Execute(CtsConnection connection)
	{
		lastExecutionInfo = null;
		if (!isConfigured)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3678417u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.High, "QS: Cannot execute query suggestion provider: 'QueryLogsQuerySuggestionProvider' since it has not been configured yet.");
			return;
		}
		Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3678418u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Entering query logs query suggestion provider.");
		parameters["Correlation"] = Guid.NewGuid().ToString();
		FlowExecutionInfo flowExecutionInfo = connection.StartFlow("Microsoft.QuerySuggestionsQueryLogsFlow", parameters);
		if (flowExecutionInfo == null)
		{
			string @string = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_CouldNotStartDeploymentFlow);
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, parameters["Correlation"], searchServiceApplication.Id, parameters["DictionaryName"], Components.FlowExecution.ToString(), @string);
			return;
		}
		Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentStarted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, parameters["Correlation"], searchServiceApplication.Id, parameters["DictionaryName"], "", flowExecutionInfo.FlowIdentifier, "Microsoft.QuerySuggestionsQueryLogsFlow");
		DateTime utcNow = DateTime.UtcNow;
		while (flowExecutionInfo.State == EvaluationState.Running)
		{
			TimeSpan timeSpan = DateTime.UtcNow - utcNow;
			if (timeSpan > MaxFlowExecutionTime)
			{
				string text = string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_Format_FlowExceededMaximumProcessingTime), new object[2] { flowExecutionInfo.Name, MaxFlowExecutionTime });
				text = ((!connection.AbortFlow(flowExecutionInfo)) ? (text + string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_Format_FailedToStopFlow), new object[1] { flowExecutionInfo.FlowIdentifier })) : (text + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DictionaryUpdateJobDefinition_FlowAborted)));
				Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, parameters["Correlation"], searchServiceApplication.Id, parameters["DictionaryName"], Components.FlowExecution.ToString(), text);
				return;
			}
			Thread.Sleep(PollingInterval);
			flowExecutionInfo = connection.GetFlowStatus();
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(flowExecutionInfo, "info");
		}
		if (flowExecutionInfo.State != EvaluationState.Completed)
		{
			string string2 = string.Format(CultureInfo.InvariantCulture, "Deployment (flow:{0}) for query suggestion dictionary {1} did not complete successfully. Flow execution state was: {2}. Failure: {3}, Cause: {4}.", "Microsoft.QuerySuggestionsQueryLogsFlow", "Microsoft.QuerySuggestions.QueryLogs", flowExecutionInfo.State, flowExecutionInfo.FailMessage, flowExecutionInfo.FailCause);
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentFailed.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, parameters["Correlation"], searchServiceApplication.Id, parameters["DictionaryName"], Components.FlowExecution.ToString(), string2);
		}
		else
		{
			lastExecutionInfo = flowExecutionInfo;
			Microsoft.Ceres.Diagnostics.ULSEvent.eventLinguisticsDictionaryDeploymentCompleted.Send(Microsoft.Ceres.Diagnostics.ULS.LogSourceName, parameters["Correlation"], searchServiceApplication.Id, parameters["DictionaryName"], "", flowExecutionInfo.FlowIdentifier, "Microsoft.QuerySuggestionsQueryLogsFlow");
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(3678419u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Medium, "Leaving query logs query suggestion provider.");
		}
	}

	public void Configure(SearchServiceApplication ssa)
	{
		searchServiceApplication = ssa;
		parameters["ConnectionString"] = ssa.SearchSettingsDatabaseConnectionString;
		parameters["SearchServiceApplicationId"] = ssa.Id.ToString();
		parameters["InjectSystemInfoOperators"] = "false";
		parameters["DictionaryName"] = "Microsoft.QuerySuggestions.QueryLogs";
		isConfigured = true;
	}
}
