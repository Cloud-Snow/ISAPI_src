using System.Collections.Generic;
using System.Globalization;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Security;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Health;

namespace Microsoft.Office.Server.Administration;

internal class StateServicePausedDatabaseHealthRule : SPHealthAnalysisRule
{
	private List<string> stateServiceApplicationsWithErrors = new List<string>();

	public override long KnowledgeBaseArticleId => 142646L;

	public override string Explanation => string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("StateServiceDatabasePausedExplanation"), new object[1] { string.Join(", ", stateServiceApplicationsWithErrors.ToArray()) });

	public override string Remedy => StringResourceManager.GetString("StateServiceDatabasePausedRemedy");

	public override string Summary => StringResourceManager.GetString("StateServiceDatabasePausedSummary");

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
				if (!(null == stateServiceApplication))
				{
					bool flag = false;
					foreach (StateDatabase database in stateServiceApplication.Databases)
					{
						if (!database.Paused)
						{
							flag = false;
							break;
						}
						flag = true;
					}
					if (flag)
					{
						stateServiceApplicationsWithErrors.Add(stateServiceApplication.Name);
					}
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
