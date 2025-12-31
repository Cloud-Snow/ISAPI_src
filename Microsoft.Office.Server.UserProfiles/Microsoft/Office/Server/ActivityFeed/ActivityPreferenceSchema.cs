using System.Data;

namespace Microsoft.Office.Server.ActivityFeed;

internal class ActivityPreferenceSchema
{
	internal enum Index
	{
		PartitionId,
		EntityId,
		ActivityTypeId
	}

	internal const string PartitionId = "PartitionId";

	internal const string ActivityTypeId = "ActivityTypeId";

	internal const string EntityId = "EntityId";

	internal const string SProc_Get = "activityFeed_GetActivityPreferences";

	internal const string SProc_Insert = "activityFeed_InsertIfNotExistsActivityPreference";

	internal const string SProc_Delete = "activityFeed_DeleteIfExistsActivityPreference";

	internal static Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping[] Mapping = new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping[3]
	{
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("PartitionId", "@partitionId", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndDelete, SqlDbType.UniqueIdentifier, -1, typeof(ActivityPreference).GetProperty("PartitionId").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("EntityId", "@EntityId", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndDelete, SqlDbType.BigInt, -1, typeof(ActivityPreference).GetProperty("EntityId").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("ActivityTypeId", "@ActivityTypeId", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndDelete, SqlDbType.BigInt, -1, typeof(ActivityPreference).GetProperty("ActivityTypeId").GetGetMethod())
	};
}
