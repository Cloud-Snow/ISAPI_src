using System;
using System.Data;
using System.Data.SqlClient;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.UserProfiles;

[Guid("F814E884-EE87-4f15-9C81-D585BDE56240")]
internal class UserProfileChangeCleanupJob : Microsoft.Office.Server.Administration.UserProfileApplicationJob
{
	public override string JobDisplayName => StringResourceManager.GetString("UserProfileApplication_UserProfileChangeCleanupJobName");

	public override string JobDescription => StringResourceManager.GetString("UserProfileApplication_UserProfileChangeCleanupJobDescription");

	public override SPSchedule DefaultSchedule => Microsoft.Office.Server.UserProfiles.ScheduledJobHelper.GetScheduleDaily(22);

	public UserProfileChangeCleanupJob()
	{
	}

	internal UserProfileChangeCleanupJob(Microsoft.Office.Server.Administration.UserProfileApplication application)
		: base(application, "UserProfileChangeCleanupJob")
	{
	}

	public override void Execute()
	{
		ULS.SendTraceTag(1869051755u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileChangeCleanupJob: Begin executing.");
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = base.UserProfileApplication;
		foreach (Guid partitionID in userProfileApplication.PartitionIDs)
		{
			ULS.SendTraceTag(964324966u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileChangeCleanupJob: Begin executing partition '{0}'.");
			CleanupEventLog(userProfileApplication, partitionID);
			ULS.SendTraceTag(964324967u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileChangeCleanupJob: End executing partition '{0}'.");
		}
		ULS.SendTraceTag(1869051756u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileChangeCleanupJob: End executing.");
	}

	internal static void CleanupEventLog(Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication, Guid partitionID)
	{
		int daysWorthOfEventsToKeep = userProfileApplication.DaysWorthOfEventsToKeep;
		DateTime dateTime = DateTime.UtcNow.AddDays(checked(-1 * daysWorthOfEventsToKeep));
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = userProfileApplication.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_DeleteUserEvents");
		sqlCommand.CommandTimeout = 3600;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@MinEventTime", SqlDbType.DateTime).Value = dateTime;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.ReturnValue;
		try
		{
			int num = 0;
			do
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
				num = (int)sqlParameter.Value;
				ULS.SendTraceTag(1869051757u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileChangeCleanupJob.CleanupEventLog(): Deleted {0} events before date '{1}'.", num, dateTime);
			}
			while (num > 0);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1869051758u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileChangeCleanupJob.CleanupEventLog(): {0}.", ex);
		}
	}
}
