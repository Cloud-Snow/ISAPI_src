using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Security;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Health;

namespace Microsoft.Office.Server.Administration;

internal class SessionStateSQLServerAgentHealthRule : SPHealthAnalysisRule
{
	public override long KnowledgeBaseArticleId => 142650L;

	public override string Explanation => StringResourceManager.GetString("SessionStateSqlServerAgentExplanation");

	public override string Remedy => StringResourceManager.GetString("SessionStateSqlServerAgentRemedy");

	public override string Summary => StringResourceManager.GetString("SessionStateSqlServerAgentSummary");

	public override SPHealthCheckErrorLevel ErrorLevel => SPHealthCheckErrorLevel.Warning;

	public override SPHealthCategory Category => SPHealthCategory.Configuration;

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
		SPHealthCheckStatus status = SPHealthCheckStatus.Passed;
		Microsoft.Office.Server.Security.SecurityContext.RunAsProcess(delegate
		{
			SessionStateService sessionStateService = SessionStateService.TryGetService(SPFarm.Local);
			if (!(sessionStateService == null) && sessionStateService.SessionStateEnabled && !(sessionStateService.Application == null))
			{
				SessionStateDatabase database = sessionStateService.Application.Database;
				if (database != null && database.HasUncleanedExpiredSessions())
				{
					status = SPHealthCheckStatus.Failed;
				}
			}
		});
		return status;
	}
}
