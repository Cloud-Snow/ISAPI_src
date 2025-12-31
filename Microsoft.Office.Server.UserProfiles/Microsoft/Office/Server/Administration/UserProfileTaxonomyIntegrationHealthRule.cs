using System.Runtime.InteropServices;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration.Health;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.Office.Server.Administration;

[Guid("1B407721-40DA-4bd4-8936-1D4C9379A6D3")]
internal class UserProfileTaxonomyIntegrationHealthRule : SPHealthAnalysisRule
{
	public override string Summary => StringResourceManager.GetString("UserProfileHealthRule_TaxonomyIntegrationSummary");

	public override string Explanation => StringResourceManager.GetString("UserProfileHealthRule_TaxonomyIntegrationExplanation");

	public override string Remedy => StringResourceManager.GetString("UserProfileHealthRule_TaxonomyIntegrationRemedy");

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

	public override long KnowledgeBaseArticleId => 142623L;

	public override SPHealthCheckStatus Check()
	{
		SPHealthCheckStatus result = SPHealthCheckStatus.Passed;
		if (Microsoft.Office.Server.Administration.UserProfileService.Service != null)
		{
			foreach (Microsoft.Office.Server.Administration.UserProfileApplication application in Microsoft.Office.Server.Administration.UserProfileService.Service.Applications)
			{
				if (!application.ServiceApplicationProxyGroup.ContainsType(typeof(MetadataWebServiceApplicationProxy)))
				{
					ULS.SendTraceTag(1701917805u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileTaxonomyIntegrationHealthRule.Check - No MetadataWebServiceApplicationProxy associated for UserProfileApp: {0}", application.Name);
					result = SPHealthCheckStatus.Failed;
				}
			}
		}
		return result;
	}
}
