using System;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.ActivityFeed;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration.Health;

namespace Microsoft.Office.Server.Administration;

[Guid("5F226339-FD2C-4d3a-A69C-9F04F80C08CC")]
internal class UserProfileActivityFeedHealthRule : SPRepairableHealthAnalysisRule
{
	public override string Summary => StringResourceManager.GetString("UserProfileHealthRule_ActivityFeedSummary");

	public override string Explanation => StringResourceManager.GetString("UserProfileHealthRule_ActivityFeedExplanation");

	public override string Remedy => StringResourceManager.GetString("UserProfileHealthRule_ActivityFeedRemedy");

	public override SPHealthCheckErrorLevel ErrorLevel => SPHealthCheckErrorLevel.Warning;

	public override SPHealthCategory Category => SPHealthCategory.Configuration;

	public override SPHealthAnalysisRuleAutomaticExecutionParameters AutomaticExecutionParameters
	{
		get
		{
			SPHealthAnalysisRuleAutomaticExecutionParameters sPHealthAnalysisRuleAutomaticExecutionParameters = new SPHealthAnalysisRuleAutomaticExecutionParameters();
			sPHealthAnalysisRuleAutomaticExecutionParameters.Schedule = SPHealthCheckSchedule.Daily;
			sPHealthAnalysisRuleAutomaticExecutionParameters.ServiceType = typeof(Microsoft.Office.Server.Administration.UserProfileService);
			sPHealthAnalysisRuleAutomaticExecutionParameters.Scope = SPHealthCheckScope.Any;
			sPHealthAnalysisRuleAutomaticExecutionParameters.RepairAutomatically = false;
			return sPHealthAnalysisRuleAutomaticExecutionParameters;
		}
	}

	public override long KnowledgeBaseArticleId => 179749L;

	public override SPHealthCheckStatus Check()
	{
		SPHealthCheckStatus result = SPHealthCheckStatus.Passed;
		if (Microsoft.Office.Server.Administration.UserProfileService.Service != null)
		{
			foreach (Microsoft.Office.Server.Administration.UserProfileApplication application in Microsoft.Office.Server.Administration.UserProfileService.Service.Applications)
			{
				Microsoft.Office.Server.ActivityFeed.ActivityFeedUPAJob job = application.GetJob<Microsoft.Office.Server.ActivityFeed.ActivityFeedUPAJob>();
				if (job != null && job.IsDisabled)
				{
					ULS.SendTraceTag(1731685232u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileActivityFeedHealthRule.Check - Activity Feed job {0} is disabled.", job.DisplayName);
					result = SPHealthCheckStatus.Failed;
				}
			}
		}
		return result;
	}

	public override SPHealthRepairStatus Repair()
	{
		SPHealthRepairStatus result = SPHealthRepairStatus.Succeeded;
		if (Microsoft.Office.Server.Administration.UserProfileService.Service != null)
		{
			foreach (Microsoft.Office.Server.Administration.UserProfileApplication application in Microsoft.Office.Server.Administration.UserProfileService.Service.Applications)
			{
				try
				{
					Microsoft.Office.Server.ActivityFeed.ActivityFeedUPAJob job = application.GetJob<Microsoft.Office.Server.ActivityFeed.ActivityFeedUPAJob>();
					if (job != null && job.IsDisabled)
					{
						ULS.SendTraceTag(1731685233u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileActivityFeedHealthRule.Repair - Repairing Activity Feed job {0}.", job.DisplayName);
						job.IsDisabled = false;
						job.Update();
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1731685234u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileActivityFeedHealthRule.Repair - Activity Feed job repair failed: {0}", ex);
					result = SPHealthRepairStatus.Failed;
				}
			}
		}
		return result;
	}
}
