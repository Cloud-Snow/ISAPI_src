using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.106.0")]
internal class UserProfileDeleteScheduleSchema : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adds UserProfile deletion schema to the Profile DB.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddUserProfileDeleteScheduleSchema);
	}
}
