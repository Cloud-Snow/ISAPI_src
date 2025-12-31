using System.Data;

namespace Microsoft.Office.Server.ActivityFeed;

internal class ActivityApplicationSchema
{
	internal enum Index
	{
		PartitionId,
		ApplicationId,
		ApplicationName,
		Description,
		CreationTime,
		LastUpdateTime,
		CreatedBy,
		ModifiedBy,
		IsSoftDeleted
	}

	internal const string ApplicationId = "ApplicationId";

	internal const string PartitionId = "PartitionId";

	internal const string ApplicationName = "ApplicationName";

	internal const string Description = "Description";

	internal const string CreationTime = "CreationTime";

	internal const string LastUpdateTime = "LastUpdateTime";

	internal const string IsSoftDeleted = "IsSoftDeleted";

	internal const string CreatedBy = "CreatedBy";

	internal const string ModifiedBy = "ModifiedBy";

	internal const string SProc_Get = "activityFeed_GetActivityApplications";

	internal const string SProc_Insert = "activityFeed_InsertActivityApplications";

	internal const string SProc_Update = "activityFeed_UpdateActivityApplications";

	internal static Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping[] Mapping = new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping[9]
	{
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("PartitionId", "@partitionId", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.UniqueIdentifier, -1, typeof(ActivityApplication).GetProperty("PartitionId").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("ApplicationId", "@ApplicationId", Microsoft.Office.Server.ActivityFeed.WriteParameterType.UpdateAndDelete, SqlDbType.BigInt, -1, typeof(ActivityApplication).GetProperty("ApplicationId").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("ApplicationName", "@ApplicationName", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.NVarChar, 256, typeof(ActivityApplication).GetProperty("ApplicationName").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("Description", "@Description", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.NVarChar, 1000, typeof(ActivityApplication).GetProperty("Description").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("CreationTime", "@CreationTime", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertOnly, SqlDbType.DateTime, -1, typeof(ActivityApplication).GetProperty("CreationTime").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("LastUpdateTime", "@LastUpdateTime", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.DateTime, -1, typeof(ActivityApplication).GetProperty("LastUpdateTime").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("CreatedBy", "@CreatedBy", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertOnly, SqlDbType.NVarChar, 256, typeof(ActivityApplication).GetProperty("CreatedBy").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("ModifiedBy", "@ModifiedBy", Microsoft.Office.Server.ActivityFeed.WriteParameterType.UpdateOnly, SqlDbType.NVarChar, 256, typeof(ActivityApplication).GetProperty("ModifiedBy").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("IsSoftDeleted", "@IsSoftDeleted", Microsoft.Office.Server.ActivityFeed.WriteParameterType.UpdateOnly, SqlDbType.Bit, -1, typeof(ActivityApplication).GetProperty("IsSoftDeleted").GetGetMethod())
	};
}
