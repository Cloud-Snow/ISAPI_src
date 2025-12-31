using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.128.0")]
internal class AddUserProfileEventLogIndex : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Create IX_UserProfileEventLog_EventTime_RecordId index on UserProfileEventLog table.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddUserProfileEventLogIndex);
	}
}
