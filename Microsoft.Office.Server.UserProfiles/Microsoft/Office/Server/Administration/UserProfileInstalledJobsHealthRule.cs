using System;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration.Health;

namespace Microsoft.Office.Server.Administration;

[Guid("D5D552E3-B380-413b-9F45-876DB58001EA")]
internal class UserProfileInstalledJobsHealthRule : SPRepairableHealthAnalysisRule
{
	public override string Summary => StringResourceManager.GetString("UserProfileHealthRule_InstalledJobsSummary");

	public override string Explanation => StringResourceManager.GetString("UserProfileHealthRule_InstalledJobsExplanation");

	public override string Remedy => StringResourceManager.GetString("UserProfileHealthRule_InstalledJobsRemedy");

	public override SPHealthCheckErrorLevel ErrorLevel => SPHealthCheckErrorLevel.Error;

	public override SPHealthCategory Category => SPHealthCategory.Configuration;

	public override SPHealthAnalysisRuleAutomaticExecutionParameters AutomaticExecutionParameters
	{
		get
		{
			SPHealthAnalysisRuleAutomaticExecutionParameters sPHealthAnalysisRuleAutomaticExecutionParameters = new SPHealthAnalysisRuleAutomaticExecutionParameters();
			sPHealthAnalysisRuleAutomaticExecutionParameters.Schedule = SPHealthCheckSchedule.Hourly;
			sPHealthAnalysisRuleAutomaticExecutionParameters.ServiceType = typeof(Microsoft.Office.Server.Administration.UserProfileService);
			sPHealthAnalysisRuleAutomaticExecutionParameters.Scope = SPHealthCheckScope.Any;
			return sPHealthAnalysisRuleAutomaticExecutionParameters;
		}
	}

	public override long KnowledgeBaseArticleId => 159660L;

	public override SPHealthCheckStatus Check()
	{
		SPHealthCheckStatus result = SPHealthCheckStatus.Passed;
		if (Microsoft.Office.Server.Administration.UserProfileService.Service != null)
		{
			foreach (Microsoft.Office.Server.Administration.UserProfileApplication application in Microsoft.Office.Server.Administration.UserProfileService.Service.Applications)
			{
				foreach (Type type in Microsoft.Office.Server.Administration.UserProfileApplicationJob.Types)
				{
					if (type == typeof(Microsoft.Office.Server.UserProfiles.UserProfileImportJob) || type == typeof(Microsoft.Office.Server.Administration.ILMProfileSynchronizationJob))
					{
						if (application.JobExists(type))
						{
							Microsoft.Office.Server.Administration.UserProfileApplicationJob userProfileApplicationJob = ((!(type == typeof(Microsoft.Office.Server.UserProfiles.UserProfileImportJob))) ? ((Microsoft.Office.Server.Administration.UserProfileApplicationJob)application.GetJob<Microsoft.Office.Server.Administration.ILMProfileSynchronizationJob>()) : ((Microsoft.Office.Server.Administration.UserProfileApplicationJob)application.GetJob<Microsoft.Office.Server.UserProfiles.UserProfileImportJob>()));
							ULS.SendTraceTag(8775138u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileInstalledJobsHealthRule.Check - removing job of type '{0}' for UserProfileApp '{1}'", type, application.Name);
							userProfileApplicationJob.Delete();
						}
					}
					else if (!application.JobExists(type))
					{
						ULS.SendTraceTag(1714581103u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileInstalledJobsHealthRule.Check - missing job '{0}' for UserProfileApp '{1}'", type, application.Name);
						result = SPHealthCheckStatus.Failed;
					}
				}
			}
		}
		if (Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy != null)
		{
			foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxy applicationProxy in Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.ApplicationProxies)
			{
				foreach (Type type2 in Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob.Types)
				{
					if (!applicationProxy.JobExists(type2))
					{
						ULS.SendTraceTag(1714581104u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileInstalledJobsHealthRule.Check - missing job '{0}' for UserProfileAppProxy '{1}'", type2, applicationProxy.Name);
						result = SPHealthCheckStatus.Failed;
					}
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
					application.InstallJobs();
				}
				catch (Exception ex)
				{
					result = SPHealthRepairStatus.Failed;
					ULS.SendExceptionTag(1714581105u, ULSCat.msoulscat_SPS_UserProfiles, ex, "UserProfileInstalledJobsHealthRule.Repair - failed for UserProfileApp '{0}'", application.Name);
				}
			}
		}
		if (Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy != null)
		{
			foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxy applicationProxy in Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.ApplicationProxies)
			{
				try
				{
					applicationProxy.InstallJobs();
				}
				catch (Exception ex2)
				{
					result = SPHealthRepairStatus.Failed;
					ULS.SendExceptionTag(1714581106u, ULSCat.msoulscat_SPS_UserProfiles, ex2, "UserProfileInstalledJobsHealthRule.Repair - failed for UserProfileAppProxy '{0}'", applicationProxy.Name);
				}
			}
		}
		return result;
	}
}
