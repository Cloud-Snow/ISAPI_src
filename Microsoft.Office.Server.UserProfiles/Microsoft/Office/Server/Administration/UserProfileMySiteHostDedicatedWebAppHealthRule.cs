using System;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Health;

namespace Microsoft.Office.Server.Administration;

[Guid("A9A5CF50-A5F0-4a77-AB58-7C4BC3D67104")]
internal class UserProfileMySiteHostDedicatedWebAppHealthRule : SPHealthAnalysisRule
{
	public override string Summary => StringResourceManager.GetString("UserProfileHealthRule_MySiteHostDedicatedWebAppSummary");

	public override string Explanation => StringResourceManager.GetString("UserProfileHealthRule_MySiteHostDedicatedWebAppExplanation");

	public override string Remedy => StringResourceManager.GetString("UserProfileHealthRule_MySiteHostDedicatedWebAppRemedy");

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

	public override long KnowledgeBaseArticleId => 167257L;

	public override SPHealthCheckStatus Check()
	{
		SPHealthCheckStatus result = SPHealthCheckStatus.Passed;
		if (Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy != null)
		{
			foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxy applicationProxy in Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.ApplicationProxies)
			{
				foreach (Guid partitionID in applicationProxy.PartitionIDs)
				{
					string mySitePortalUrl = applicationProxy.GetMySitePortalUrl(SPUrlZone.Default, partitionID);
					if (string.IsNullOrEmpty(mySitePortalUrl))
					{
						continue;
					}
					try
					{
						using SPSite sPSite = new SPSite(mySitePortalUrl);
						try
						{
							Uri baseUri = new Uri(mySitePortalUrl);
							Uri uri = new Uri(baseUri, "/");
							using SPSite sPSite2 = new SPSite(uri.AbsoluteUri);
							if (sPSite2 == null || sPSite2.ID != sPSite.ID)
							{
								ULS.SendTraceTag(1731422823u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileMySiteHostDedicatedWebAppHealthRule.Check - non-root MySiteHost '{0}' for PartitionID '{1}' of UserProfileAppProxy '{2}'", mySitePortalUrl, partitionID, applicationProxy.Name);
								result = SPHealthCheckStatus.Failed;
							}
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(1731422824u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileMySiteHostDedicatedWebAppHealthRule.Check - failure checking root site on web app of MySiteHost '{0}' for PartitionID '{1}' of UserProfileAppProxy '{2}': {3}", mySitePortalUrl, partitionID, applicationProxy.Name, ex);
							result = SPHealthCheckStatus.Failed;
						}
					}
					catch (Exception ex2)
					{
						ULS.SendTraceTag(1731422825u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileMySiteHostDedicatedWebAppHealthRule.Check - skipping check on MySiteHost '{0}' for PartitionID '{1}' of UserProfileAppProxy '{2}': {3}", mySitePortalUrl, partitionID, applicationProxy.Name, ex2);
					}
				}
			}
		}
		return result;
	}
}
