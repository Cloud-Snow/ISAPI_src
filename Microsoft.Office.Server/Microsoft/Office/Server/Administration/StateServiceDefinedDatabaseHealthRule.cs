using System.Collections.Generic;
using System.Globalization;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Security;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Health;

namespace Microsoft.Office.Server.Administration;

internal class StateServiceDefinedDatabaseHealthRule : SPHealthAnalysisRule
{
	private List<string> stateServiceApplicationsWithErrors = new List<string>();

	public override long KnowledgeBaseArticleId => 162095L;

	public override string Explanation => string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("StateServiceDatabaseDefinedExplanation"), new object[1] { string.Join(", ", stateServiceApplicationsWithErrors.ToArray()) });

	public override string Remedy => StringResourceManager.GetString("StateServiceDatabaseDefinedRemedy");

	public override string Summary => StringResourceManager.GetString("StateServiceDatabaseDefinedSummary");

	public override SPHealthCheckErrorLevel ErrorLevel => SPHealthCheckErrorLevel.Error;

	public override SPHealthCategory Category => SPHealthCategory.Availability;

	public override SPHealthAnalysisRuleAutomaticExecutionParameters AutomaticExecutionParameters
	{
		get
		{
			SPHealthAnalysisRuleAutomaticExecutionParameters sPHealthAnalysisRuleAutomaticExecutionParameters = new SPHealthAnalysisRuleAutomaticExecutionParameters();
			sPHealthAnalysisRuleAutomaticExecutionParameters.Schedule = SPHealthCheckSchedule.Daily;
			sPHealthAnalysisRuleAutomaticExecutionParameters.Scope = SPHealthCheckScope.Any;
			sPHealthAnalysisRuleAutomaticExecutionParameters.ServiceType = typeof(SPTimerService);
			return sPHealthAnalysisRuleAutomaticExecutionParameters;
		}
	}

	public override SPHealthCheckStatus Check()
	{
		SPHealthCheckStatus result = SPHealthCheckStatus.Passed;
		stateServiceApplicationsWithErrors.Clear();
		Microsoft.Office.Server.Security.SecurityContext.RunAsProcess(delegate
		{
			StateService stateService = StateService.TryGetService(SPFarm.Local);
			if (stateService == null)
			{
				return;
			}
			foreach (SPServiceApplication application in stateService.Applications)
			{
				StateServiceApplication stateServiceApplication = application as StateServiceApplication;
				if (!(null == stateServiceApplication) && stateServiceApplication.Databases.Count == 0)
				{
					stateServiceApplicationsWithErrors.Add(stateServiceApplication.Name);
				}
			}
		});
		if (stateServiceApplicationsWithErrors.Count != 0)
		{
			result = SPHealthCheckStatus.Failed;
		}
		return result;
	}
}
