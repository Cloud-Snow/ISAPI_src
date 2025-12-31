using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.96.0")]
internal class ReAdd15PostDefinitions : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Re-add the post definitions that were deleted and not readded in AddCanFollowUpToMicrofeedPostDefinitions";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.BlogDiscussionNotifications);
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.CommunityNotifications);
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.DiscussionReplyNotifications);
	}
}
