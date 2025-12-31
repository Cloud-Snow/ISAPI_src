using System;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Health;

namespace Microsoft.Office.Server.Administration;

[Guid("0FAA7F9E-9DB4-43e9-AAB6-4DF314B9185C")]
internal class UserProfileMySiteHostHealthRule : SPHealthAnalysisRule
{
	public override string Summary => StringResourceManager.GetString("UserProfileHealthRule_MySiteHostSummary");

	public override string Explanation => StringResourceManager.GetString("UserProfileHealthRule_MySiteHostExplanation");

	public override string Remedy => StringResourceManager.GetString("UserProfileHealthRule_MySiteHostRemedy");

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

	public override long KnowledgeBaseArticleId => 142613L;

	public override SPHealthCheckStatus Check()
	{
		SPHealthCheckStatus result = SPHealthCheckStatus.Passed;
		if (Microsoft.Office.Server.Administration.UserProfileService.Service != null)
		{
			foreach (Microsoft.Office.Server.Administration.UserProfileApplication application in Microsoft.Office.Server.Administration.UserProfileService.Service.Applications)
			{
				foreach (Guid partitionID in application.PartitionIDs)
				{
					string mySitePortalUrl = application.GetMySitePortalUrl(SPUrlZone.Default, partitionID);
					if (string.IsNullOrEmpty(mySitePortalUrl))
					{
						ULS.SendTraceTag(1702244726u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileMySiteHostHealthRule.Check - No MySiteHost associated for partition '{0}' of UserProfileApp '{1}'", partitionID, application.Name);
						result = SPHealthCheckStatus.Failed;
					}
				}
			}
		}
		return result;
	}
}
