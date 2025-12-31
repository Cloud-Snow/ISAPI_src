using System;
using System.Data;
using System.Data.SqlClient;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles;

[Guid("E4A4A367-CE51-4621-B814-A011325573A5")]
internal class UserProfileChangeJob : Microsoft.Office.Server.Administration.UserProfileApplicationJob
{
	private const int daysAheadToScanForAnniversaries = 3;

	private const int c_UpdateOrgInProcess = -1;

	private const int c_UpdateOrgHitMaximum = 500;

	[Persisted]
	private bool generateAnniversaries;

	public override string JobDisplayName => StringResourceManager.GetString("UserProfileApplication_UserProfileChangeJobName");

	public override SPSchedule DefaultSchedule => Microsoft.Office.Server.UserProfiles.ScheduledJobHelper.GetScheduleHourly();

	public override string JobDescription => StringResourceManager.GetString("UserProfileApplication_UserProfileChangeJobDesc");

	public bool GenerateAnniversaries
	{
		get
		{
			return generateAnniversaries;
		}
		set
		{
			ULS.SendTraceTag(3441096u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileChangeCleanupJob: Changing GenerateAnniversaries from '{0} to '{1}'", generateAnniversaries, value);
			generateAnniversaries = value;
		}
	}

	public UserProfileChangeJob()
	{
	}

	internal UserProfileChangeJob(Microsoft.Office.Server.Administration.UserProfileApplication application)
		: base(application, "UserProfileChangeJob")
	{
	}

	public override void Execute()
	{
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = base.UserProfileApplication;
		if (GenerateAnniversaries)
		{
			GenerateAnniversaryEvents(userProfileApplication, SPServiceApplicationUtilities.DefaultPartitionId);
		}
		else
		{
			ULS.SendTraceTag(3441097u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileChangeJob: Skipping GenerateAnniversaryEvents");
		}
	}

	internal static void GenerateAnniversaryEvents(Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication, Guid partitionID)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = userProfileApplication.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GenerateAnniversaryEvents");
		sqlCommand.CommandTimeout = 3600;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@DaysAheadToScan", SqlDbType.Int).Value = 3;
		try
		{
			ULS.SendTraceTag(1869051764u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileChangeJob.GenerateAnniversaryEvents: Begin.");
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			ULS.SendTraceTag(1869051765u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileChangeJob.GenerateAnniversaryEvents: End.");
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1869051766u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileChangeJob.GenerateAnniversaryEvents: Error updating anniversary events: {0}.", ex);
		}
	}
}
