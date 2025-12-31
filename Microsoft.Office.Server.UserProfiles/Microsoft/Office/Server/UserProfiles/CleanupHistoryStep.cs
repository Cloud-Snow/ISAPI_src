using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.UserProfiles.Synchronization;

namespace Microsoft.Office.Server.UserProfiles;

internal class CleanupHistoryStep : Microsoft.Office.Server.UserProfiles.UserProfileImportJob.SyncJobStep
{
	public override SynchronizationStage Stage => SynchronizationStage.StartSynchronization;

	public CleanupHistoryStep(Microsoft.Office.Server.UserProfiles.UserProfileImportJob parentJob, bool disabled)
		: base(parentJob, disabled)
	{
	}

	protected override void InitResources(IDictionary<string, int> resources)
	{
	}

	protected override SynchronizationState Execute()
	{
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = base.UserProfileApplication;
		string endingBefore = DateTime.UtcNow.AddDays(checked(-parentJob.KeepHistoryInterval)).ToString("yyyy-MM-dd HH:mm:ss.ff", CultureInfo.InvariantCulture);
		MiisServer.ServerCollection instances = MiisServer.GetInstances(userProfileApplication.ILMMachineName);
		foreach (MiisServer item in instances)
		{
			using (item)
			{
				string text = item.ClearRuns(endingBefore);
				if (text != "success")
				{
					throw new InvalidOperationException(text);
				}
			}
		}
		Microsoft.Office.Server.Administration.BaseDatabase synchronizationDatabase = userProfileApplication.SynchronizationDatabase;
		if (synchronizationDatabase != null && !synchronizationDatabase.IsReadOnly)
		{
			using SqlCommand sqlCommand = new SqlCommand("\r\nDECLARE @numDeletedRows int\r\nDECLARE @batchSize int SET @batchSize = 10000\r\n\r\nSET @numDeletedRows = @batchSize\r\nWHILE @numDeletedRows = @batchSize\r\n    EXEC dbo.TruncateInstanceData @objectLimit = @batchSize, @retentionPeriodInDays = @keepInterval, @numDeletedRows = @numDeletedRows OUTPUT\r\n\r\nSET @numDeletedRows = @batchSize\r\nWHILE @numDeletedRows = @batchSize\r\n    EXEC dbo.TruncateObjectsInternal @objectLimit = @batchSize, @retentionPeriodInDays = @keepInterval, @numDeletedRows = @numDeletedRows OUTPUT\r\n\r\nSET @numDeletedRows = @batchSize\r\nWHILE @numDeletedRows <> 0\r\n    EXEC dbo.TruncateSystemObjects @requestLimit = @batchSize, @numDeletedRows = @numDeletedRows OUTPUT\r\n");
			sqlCommand.Parameters.Add("@keepInterval", SqlDbType.Int).Value = parentJob.KeepHistoryInterval;
			sqlCommand.CommandTimeout = 1200;
			synchronizationDatabase.SqlSession.ExecuteNonQuery(sqlCommand);
		}
		return SynchronizationState.Idle;
	}
}
