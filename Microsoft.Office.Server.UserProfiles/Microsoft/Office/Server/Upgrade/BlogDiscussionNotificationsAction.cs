using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.62.0")]
internal class BlogDiscussionNotificationsAction : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adds new User Profile privacy properties and feed definitions for new blog/discussion posts";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.BlogDiscussionNotifications);
	}
}
