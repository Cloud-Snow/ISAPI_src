using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.77.0")]
internal class CommunityNotificationsAction : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adds new feed definitions for community activity posts";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.CommunityNotifications);
	}
}
