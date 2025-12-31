using System;
using System.Data;
using System.Data.SqlClient;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration.Health;

namespace Microsoft.Office.Server.Administration;

internal class UserProfileLeadersExplicitlyAssignedHealthRule : SPHealthAnalysisRule
{
	public override string Summary => StringResourceManager.GetString(LocStringId.UserProfileHealthRule_LeadersExplicitlyAssignedSummary);

	public override string Explanation => StringResourceManager.GetString(LocStringId.UserProfileHealthRule_LeadersExplicitlyAssignedExplanation);

	public override string Remedy => StringResourceManager.GetString(LocStringId.UserProfileHealthRule_LeadersExplicitlyAssignedRemedy);

	public override SPHealthCheckErrorLevel ErrorLevel => SPHealthCheckErrorLevel.Warning;

	public override SPHealthCategory Category => SPHealthCategory.Configuration;

	public override SPHealthAnalysisRuleAutomaticExecutionParameters AutomaticExecutionParameters
	{
		get
		{
			SPHealthAnalysisRuleAutomaticExecutionParameters sPHealthAnalysisRuleAutomaticExecutionParameters = new SPHealthAnalysisRuleAutomaticExecutionParameters();
			sPHealthAnalysisRuleAutomaticExecutionParameters.Schedule = SPHealthCheckSchedule.Monthly;
			sPHealthAnalysisRuleAutomaticExecutionParameters.ServiceType = typeof(Microsoft.Office.Server.Administration.UserProfileService);
			sPHealthAnalysisRuleAutomaticExecutionParameters.Scope = SPHealthCheckScope.Any;
			return sPHealthAnalysisRuleAutomaticExecutionParameters;
		}
	}

	public override long KnowledgeBaseArticleId => 248249L;

	public override SPHealthCheckStatus Check()
	{
		SPHealthCheckStatus sPHealthCheckStatus = SPHealthCheckStatus.Passed;
		if (Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy != null)
		{
			foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxy applicationProxy in Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.ApplicationProxies)
			{
				foreach (Guid partitionID in applicationProxy.PartitionIDs)
				{
					using SqlCommand sqlCommand = new SqlCommand();
					string dbSchema;
					SqlSession profileDatabaseSqlSession = applicationProxy.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
					sqlCommand.CommandType = CommandType.StoredProcedure;
					sqlCommand.SetCommandText(dbSchema, "profile_GetLeaders");
					sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
					sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
					try
					{
						using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
						if (!sqlDataReader.Read())
						{
							ULS.SendTraceTag(2172880u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileLeadersExplicitlyAssignedHealthRule.Check - leaders are not explicitly assigned for PartitionID '{0}' of UserProfileAppProxy '{1}'", partitionID, applicationProxy.Name);
							if (sPHealthCheckStatus != SPHealthCheckStatus.Failed)
							{
								sPHealthCheckStatus = SPHealthCheckStatus.Failed;
							}
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(2172881u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfileLeadersExplicitlyAssignedHealthRule.Check - skipping check for PartitionID '{0}' of UserProfileAppProxy '{1}': {2}", partitionID, applicationProxy.Name, ex);
					}
				}
			}
		}
		return sPHealthCheckStatus;
	}
}
