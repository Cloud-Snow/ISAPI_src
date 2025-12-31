using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.87.0")]
internal class DiscussionReplyNotificationsAction : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adds new User Profile feed definition for community discussions replies";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.DiscussionReplyNotifications);
	}
}
