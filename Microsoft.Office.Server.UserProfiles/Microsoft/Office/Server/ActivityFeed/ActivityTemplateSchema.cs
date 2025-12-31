using System.Data;

namespace Microsoft.Office.Server.ActivityFeed;

internal class ActivityTemplateSchema
{
	internal enum Index
	{
		PartitionId,
		ActivityTemplateId,
		ActivityTypeId,
		CreationTime,
		LastUpdateTime,
		TitleFormatLocStringName,
		TitleFormatLocStringResourceFile,
		IsMultivalued,
		CreatedBy,
		ModifiedBy
	}

	internal const string ActivityTemplateId = "ActivityTemplateId";

	internal const string PartitionId = "PartitionId";

	internal const string ActivityTypeId = "ActivityTypeId";

	internal const string CreationTime = "CreationTime";

	internal const string LastUpdateTime = "LastUpdateTime";

	internal const string TitleFormatLocStringName = "TitleFormatLocStringName";

	internal const string TitleFormatLocStringResourceFile = "TitleFormatLocStringResourceFile";

	internal const string IsMultivalued = "IsMultivalued";

	internal const string CreatedBy = "CreatedBy";

	internal const string ModifiedBy = "ModifiedBy";

	internal const string SProc_Get = "activityFeed_GetActivityTemplates";

	internal const string SProc_Insert = "activityFeed_InsertActivityTemplates";

	internal const string SProc_Update = "activityFeed_UpdateActivityTemplates";

	internal const string SProc_Delete = "activityFeed_DeleteActivityTemplates";

	internal static Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping[] Mapping = new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping[10]
	{
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("PartitionId", "@partitionId", Microsoft.Office.Server.ActivityFeed.WriteParameterType.Always, SqlDbType.UniqueIdentifier, -1, typeof(ActivityTemplate).GetProperty("PartitionId").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("ActivityTemplateId", "@ActivityTemplateId", Microsoft.Office.Server.ActivityFeed.WriteParameterType.UpdateAndDelete, SqlDbType.BigInt, -1, typeof(ActivityTemplate).GetProperty("ActivityTemplateId").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("ActivityTypeId", "@ActivityTypeId", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertOnly, SqlDbType.BigInt, -1, typeof(ActivityTemplate).GetProperty("ActivityTypeId").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("CreationTime", "@CreationTime", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertOnly, SqlDbType.DateTime, -1, typeof(ActivityTemplate).GetProperty("CreationTime").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("LastUpdateTime", "@LastUpdateTime", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.DateTime, -1, typeof(ActivityTemplate).GetProperty("LastUpdateTime").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("TitleFormatLocStringName", "@TitleFormatLocStringName", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.NVarChar, 256, typeof(ActivityTemplate).GetProperty("TitleFormatLocStringName").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("TitleFormatLocStringResourceFile", "@TitleFormatLocStringResourceFile", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.NVarChar, 256, typeof(ActivityTemplate).GetProperty("TitleFormatLocStringResourceFile").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("IsMultivalued", "@IsMultivalued", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertAndUpdate, SqlDbType.Bit, -1, typeof(ActivityTemplate).GetProperty("IsMultivalued").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("CreatedBy", "@CreatedBy", Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertOnly, SqlDbType.NVarChar, 256, typeof(ActivityTemplate).GetProperty("CreatedBy").GetGetMethod()),
		new Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping("ModifiedBy", "@ModifiedBy", Microsoft.Office.Server.ActivityFeed.WriteParameterType.UpdateOnly, SqlDbType.NVarChar, 256, typeof(ActivityTemplate).GetProperty("ModifiedBy").GetGetMethod())
	};
}
