using System.Data;

namespace Microsoft.Office.Server.ActivityFeed;

internal class ActivityTypeSchema
{
	internal enum Index
	{
		PartitionId,
		ActivityTypeId,
		ApplicationId,
		ActivityTypeName,
		ActivityTypeNameLocStringResourceFile,
		ActivityTypeNameLocStringName,
		Description,
		CreationTime,
		LastUpdateTime,
		AllowRollup,
		IsConsolidated,
		IsPublished,
		GatheringInterval,
		ItemTimeToLive,
		CreatedBy,
		ModifiedBy,
		IsSoftDeleted
	}

	internal const string ActivityTypeId = "ActivityTypeId";

	internal const string ApplicationId = "ApplicationId";

	internal const string PartitionId = "PartitionId";

	internal const string ActivityTypeName = "ActivityTypeName";

	internal const string ActivityTypeNameLocStringResourceFile = "ActivityTypeNameLocStringResourceFile";

	internal const string ActivityTypeNameLocStringName = "ActivityTypeNameLocStringName";

	internal const string Description = "Description";

	internal const string CreationTime = "CreationTime";

	internal const string LastUpdateTime = "LastUpdateTime";

	internal const string LogoUrl = "LogoUrl";

	internal const string IsSoftDeleted = "IsSoftDeleted";

	internal const string AllowRollup = "AllowRollup";

	internal const string IsConsolidated = "IsConsolidated";

	internal const string IsPublished = "IsPublished";

	internal const string GatheringInterval = "GatheringInterval";

	internal const string ItemTimeToLive = "ItemTimeToLive";

	internal const string CreatedBy = "CreatedBy";

	internal const string ModifiedBy = "ModifiedBy";

	internal const string SProc_Get = "activityFeed_GetActivityTypes";

	internal const string SProc_Insert = "activityFeed_InsertActivityTypes";

	internal const string SProc_Update = "activityFeed_UpdateActivityTypes";

	internal const string SProc_Delete = "activityFeed_DeleteActivityTypes";

	internal static Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping[] Mapping = new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping[17]
	{
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("PartitionId", "@partitionId", Microsoft.Office.Server.ActivityFeed.WriteParameterType.Always, SqlDbType.UniqueIdentifier, -1, typeof(ActivityType).GetProperty("PartitionId").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("ActivityTypeId", "@ActivityTypeId", Microsoft.Office.Server.ActivityFeed.WriteParameterType.UpdateAndDelete, SqlDbType.BigInt, -1, typeof(ActivityType).GetProperty("ActivityTypeId").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("ApplicationId", "@ApplicationId", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.BigInt, -1, typeof(ActivityType).GetProperty("ApplicationId").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("ActivityTypeName", "@ActivityTypeName", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.NVarChar, 256, typeof(ActivityType).GetProperty("ActivityTypeName").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("ActivityTypeNameLocStringResourceFile", "@ActivityTypeNameLocStringResourceFile", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.NVarChar, 256, typeof(ActivityType).GetProperty("ActivityTypeNameLocStringResourceFile").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("ActivityTypeNameLocStringName", "@ActivityTypeNameLocStringName", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.NVarChar, 256, typeof(ActivityType).GetProperty("ActivityTypeNameLocStringName").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("Description", "@Description", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.NVarChar, 1000, typeof(ActivityType).GetProperty("Description").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("CreationTime", "@CreationTime", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertOnly, SqlDbType.DateTime, -1, typeof(ActivityType).GetProperty("CreationTime").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("LastUpdateTime", "@LastUpdateTime", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.DateTime, -1, typeof(ActivityType).GetProperty("LastUpdateTime").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("AllowRollup", "@AllowRollup", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.Bit, -1, typeof(ActivityType).GetProperty("AllowRollup").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("IsConsolidated", "@IsConsolidated", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.Bit, -1, typeof(ActivityType).GetProperty("IsConsolidated").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("IsPublished", "@IsPublished", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.Bit, -1, typeof(ActivityType).GetProperty("IsPublished").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("GatheringInterval", "@GatheringInterval", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.Int, -1, typeof(ActivityType).GetProperty("GatheringInterval").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("ItemTimeToLive", "@ItemTimeToLive", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.Int, -1, typeof(ActivityType).GetProperty("ItemTimeToLive").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("CreatedBy", "@CreatedBy", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertOnly, SqlDbType.NVarChar, 256, typeof(ActivityType).GetProperty("CreatedBy").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("ModifiedBy", "@ModifiedBy", Microsoft.Office.Server.ActivityFeed.WriteParameterType.UpdateOnly, SqlDbType.NVarChar, 256, typeof(ActivityType).GetProperty("ModifiedBy").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("IsSoftDeleted", "@IsSoftDeleted", Microsoft.Office.Server.ActivityFeed.WriteParameterType.UpdateOnly, SqlDbType.Bit, -1, typeof(ActivityType).GetProperty("IsSoftDeleted").GetGetMethod())
	};
}
