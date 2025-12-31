using System.Data;

namespace Microsoft.Office.Server.ActivityFeed;

internal class ActivityEventSchema
{
	internal enum Index
	{
		PartitionId,
		ActivityEventId,
		EntityTypeId,
		EntityId,
		ActivityTypeId,
		CreationTime,
		LastUpdateTime,
		TemplateVariable,
		IsRolledUp,
		ItemPrivacy_Consolidated
	}

	internal const string Id = "Id";

	internal const string AccountName = "AccountName";

	internal const string ActivityEventId = "ActivityEventId";

	internal const string PartitionId = "PartitionId";

	internal const string EntityTypeId = "EntityTypeId";

	internal const string EntityId = "EntityId";

	internal const string ActivityTypeId = "ActivityTypeId";

	internal const string CreationTime = "CreationTime";

	internal const string LastUpdateTime = "LastUpdateTime";

	internal const string TemplateVariable = "TemplateVariable";

	internal const string IsRolledUp = "IsRolledUp";

	internal const string ItemPrivacy = "ItemPrivacy";

	internal const string MinEventTimeParam = "@minEventTime";

	internal const string BatchSizeParam = "@batchSize";

	internal const string PublisherPartitionIdParam = "@publisherPartitionId";

	internal const string PublisherEntityIdParam = "@publisherEntityId";

	internal const string ViewerPartitionIdParam = "@viewerPartitionId";

	internal const string ViewerEntityIdParam = "@viewerEntityId";

	internal const string ViewerRights = "@viewerRights";

	internal const string UseStoredPreferencesParam = "@useStoredPreferences";

	internal const int Index_ActivityEventId_Published = 0;

	internal const int Index_PartitionId_Published = 0;

	internal const int Index_EntityId_Published = 3;

	internal const int Index_ActivityTypeId_Published = 4;

	internal const int Index_ActivityEventId_Consolidated = 1;

	internal const int Index_PartitionId_Consolidated = 0;

	internal const int Index_EntityId_Consolidated = 3;

	internal const int Index_ActivityTypeId_Consolidated = 4;

	internal const string SProc_GetPublished = "activityFeed_GetActivityEventsPublished";

	internal const string SProc_InsertPublished = "activityFeed_InsertActivityEventsPublished";

	internal const string SProc_UpdatePublished = "activityFeed_UpdateActivityEventsPublished";

	internal const string SProc_DeletePublished = "activityFeed_DeleteActivityEventsPublished";

	internal const string SProc_GetLatestLastUpdateTimePublished = "activityFeed_GetLatestLastUpdateTimePublished";

	internal const string SProc_GetConsolidated = "activityFeed_GetActivityEventsConsolidated";

	internal const string SProc_InsertConsolidated = "activityFeed_InsertActivityEventsConsolidated";

	internal const string SProc_UpdateConsolidated = "activityFeed_UpdateActivityEventsConsolidated";

	internal const string SProc_DeleteConsolidated = "activityFeed_DeleteActivityEventsConsolidated";

	internal const string SProc_GetLatestLastUpdateTimeConsolidated = "activityFeed_GetLatestLastUpdateTimeConsolidated";

	internal static readonly Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping[] MappingPublished;

	internal static readonly Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping[] MappingConsolidated;

	static ActivityEventSchema()
	{
		MappingPublished = new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping[10]
		{
			new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("PartitionId", "@partitionId", Microsoft.Office.Server.ActivityFeed.WriteParameterType.Always, SqlDbType.UniqueIdentifier, -1, typeof(ActivityEvent).GetProperty("PartitionId").GetGetMethod()),
			new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("ActivityEventId", "@ActivityEventId", Microsoft.Office.Server.ActivityFeed.WriteParameterType.UpdateAndDelete, SqlDbType.BigInt, -1, typeof(ActivityEvent).GetProperty("ActivityEventId").GetGetMethod()),
			new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("EntityTypeId", "@EntityTypeId", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertOnly, SqlDbType.NVarChar, 50, typeof(ActivityEvent).GetProperty("EntityTypeId").GetGetMethod()),
			new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("EntityId", "@EntityId", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertOnly, SqlDbType.BigInt, -1, typeof(ActivityEvent).GetProperty("EntityId").GetGetMethod()),
			new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("ActivityTypeId", "@ActivityTypeId", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertOnly, SqlDbType.BigInt, -1, typeof(ActivityEvent).GetProperty("ActivityTypeId").GetGetMethod()),
			new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("CreationTime", "@CreationTime", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertOnly, SqlDbType.DateTime, -1, typeof(ActivityEvent).GetProperty("CreationTime").GetGetMethod()),
			new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("LastUpdateTime", "@LastUpdateTime", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.DateTime, -1, typeof(ActivityEvent).GetProperty("LastUpdateTime").GetGetMethod()),
			new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("TemplateVariable", "@TemplateVariable", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.NVarChar, 4000, typeof(ActivityEvent).GetProperty("TemplateVariable").GetGetMethod()),
			new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("IsRolledUp", "@IsRolledUp", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.Bit, -1, typeof(ActivityEvent).GetProperty("IsRolledUp").GetGetMethod()),
			new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("ItemPrivacy", "@ItemPrivacy", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.Int, -1, typeof(ActivityEvent).GetProperty("ItemPrivacy").GetGetMethod())
		};
		checked
		{
			MappingConsolidated = new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping[MappingPublished.Length - 1];
			for (int i = 0; i < MappingConsolidated.Length; i++)
			{
				MappingConsolidated[i] = MappingPublished[i];
			}
		}
	}
}
