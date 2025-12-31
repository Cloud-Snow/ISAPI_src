using System.Runtime.InteropServices;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration.Health;

namespace Microsoft.Office.Server.Administration;

[Guid("7EA9F5BA-1936-49a7-8E0C-495278EC6365")]
internal class UserProfileSearchIntegrationHealthRule : SPHealthAnalysisRule
{
	public override string Summary => StringResourceManager.GetString("UserProfileHealthRule_SearchIntegrationSummary");

	public override string Explanation => StringResourceManager.GetString("UserProfileHealthRule_SearchIntegrationExplanation");

	public override string Remedy => StringResourceManager.GetString("UserProfileHealthRule_SearchIntegrationRemedy");

	public override SPHealthCheckErrorLevel ErrorLevel => SPHealthCheckErrorLevel.Warning;

	public override SPHealthCategory Category => SPHealthCategory.Configuration;

	public override SPHealthAnalysisRuleAutomaticExecutionParameters AutomaticExecutionParameters
	{
		get
		{
			SPHealthAnalysisRuleAutomaticExecutionParameters sPHealthAnalysisRuleAutomaticExecutionParameters = new SPHealthAnalysisRuleAutomaticExecutionParameters();
			sPHealthAnalysisRuleAutomaticExecutionParameters.Schedule = SPHealthCheckSchedule.Weekly;
			sPHealthAnalysisRuleAutomaticExecutionParameters.ServiceType = typeof(Microsoft.Office.Server.Administration.UserProfileService);
			sPHealthAnalysisRuleAutomaticExecutionParameters.Scope = SPHealthCheckScope.Any;
			return sPHealthAnalysisRuleAutomaticExecutionParameters;
		}
	}

	public override long KnowledgeBaseArticleId => 142612L;

	public override SPHealthCheckStatus Check()
	{
		SPHealthCheckStatus result = SPHealthCheckStatus.Passed;
		if (Microsoft.Office.Server.Administration.UserProfileService.Service != null)
		{
			foreach (Microsoft.Office.Server.Administration.UserProfileApplication application in Microsoft.Office.Server.Administration.UserProfileService.Service.Applications)
			{
				if (!application.ServiceApplicationProxyGroup.ContainsType(typeof(SearchServiceApplicationProxy)))
				{
					ULS.SendTraceTag(1714581107u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileSearchIntegrationHealthRule.Check - No SearchApplicationProxy associated for UserProfileApp: {0}", application.Name);
					result = SPHealthCheckStatus.Failed;
				}
			}
		}
		return result;
	}
}
