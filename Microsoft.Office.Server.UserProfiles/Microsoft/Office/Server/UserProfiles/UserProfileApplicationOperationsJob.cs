using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

[Guid("89ca94d4-b851-4922-ac41-0c5b76e21cfc")]
internal class UserProfileApplicationOperationsJob : Microsoft.Office.Server.Administration.UserProfileApplicationJob
{
	private sealed class DirectoryObjectOperation
	{
		public Guid PartitionId { get; set; }

		public Guid Id { get; set; }

		public Microsoft.Office.Server.UserProfiles.TenantManager.ResourceOperationType OperationType { get; set; }

		public override string ToString()
		{
			return string.Format(CultureInfo.InvariantCulture, "Operation [{0}] for object [Id={1}, PartitionId={2}].", new object[3] { OperationType, Id, PartitionId });
		}
	}

	public override SPSchedule DefaultSchedule
	{
		get
		{
			SPMinuteSchedule sPMinuteSchedule = new SPMinuteSchedule();
			sPMinuteSchedule.Interval = 5;
			return sPMinuteSchedule;
		}
	}

	public override string JobDisplayName => StringResourceManager.GetString("UserProfileApplication_BackgroundOperationsJobName");

	public override string JobDescription => StringResourceManager.GetString("UserProfileApplication_BackgroundOperationsJobDescription");

	public UserProfileApplicationOperationsJob()
	{
	}

	internal UserProfileApplicationOperationsJob(Microsoft.Office.Server.Administration.UserProfileApplication application)
		: base(application, "BackgroundOperationsJob")
	{
	}

	public override void Execute()
	{
		if (!Microsoft.Office.Server.UserProfiles.TenantManager.IsUPABackgroundOperationsJobDeleteTenantFlightEnabled)
		{
			ULS.SendTraceTag(6554305u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileApplicationOperationsJob: Flight [Name=UPABackgroundOperationsJobDeleteTenant] is disabled. Job run aborted.");
			return;
		}
		try
		{
			ULS.SendTraceTag(6554306u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfileApplicationOperationsJob: Begin executing.");
			if (!base.IsProfileDatabaseOnline)
			{
				ULS.SendTraceTag(6554307u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileApplicationOperationsJob: Profile Database is not online. Job run aborted.");
			}
			else
			{
				InternalExecution();
			}
		}
		catch (Exception ex)
		{
			if (SPUtility.FIsFatalException(ex))
			{
				throw;
			}
			ULS.SendTraceTag(6554308u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileApplicationOperationsJob: Job has failed with exception: {0}.", ex);
		}
		finally
		{
			ULS.SendTraceTag(6554309u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfileApplicationOperationsJob: End executing.");
		}
	}

	private void InternalExecution()
	{
		Queue<DirectoryObjectOperation> queue = ReadTenantDirectoryObjecQueue();
		if (queue.Count == 0)
		{
			ULS.SendTraceTag(6554310u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Background operations queue is empty. No work to do.");
			return;
		}
		ULS.SendTraceTag(6554311u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Background operations queue retrieved with [{0}] entries.", queue.Count);
		while (queue.Count > 0)
		{
			DirectoryObjectOperation directoryObjectOperation = queue.Dequeue();
			try
			{
				if (directoryObjectOperation.OperationType == Microsoft.Office.Server.UserProfiles.TenantManager.ResourceOperationType.Delete)
				{
					base.UserProfileApplication.RemoveTenant(directoryObjectOperation.Id);
					continue;
				}
				ULS.SendTraceTag(6554312u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0} is not supported and will be skipped.", directoryObjectOperation);
			}
			catch (Exception ex)
			{
				if (SPUtility.FIsFatalException(ex))
				{
					throw;
				}
				ULS.SendTraceTag(6554313u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileApplicationOperationsJob: Tenant {0} failed. Exception: {1}.", directoryObjectOperation, ex);
			}
		}
	}

	private Queue<DirectoryObjectOperation> ReadTenantDirectoryObjecQueue()
	{
		Queue<DirectoryObjectOperation> queue = new Queue<DirectoryObjectOperation>();
		foreach (Microsoft.Office.Server.UserProfiles.SqlSessionSchemaPair profileDatabaseSqlSession in base.UserProfileApplication.GetProfileDatabaseSqlSessions())
		{
			using SqlCommand sqlCommand = new SqlCommand();
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(profileDatabaseSqlSession.SchemaName, "GetDirectoryObjectQueueForProcessing");
			sqlCommand.Parameters.Add("@DirectoryObjectType", SqlDbType.TinyInt).Value = 4;
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.Session.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				DirectoryObjectOperation directoryObjectOperation = new DirectoryObjectOperation();
				directoryObjectOperation.PartitionId = sqlDataReader.GetGuid(0);
				directoryObjectOperation.Id = sqlDataReader.GetGuid(1);
				directoryObjectOperation.OperationType = (Microsoft.Office.Server.UserProfiles.TenantManager.ResourceOperationType)sqlDataReader.GetByte(2);
				DirectoryObjectOperation item = directoryObjectOperation;
				queue.Enqueue(item);
			}
		}
		return queue;
	}
}
