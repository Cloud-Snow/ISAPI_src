using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.86.0")]
internal class ProfileFeedPropertyReplicationUpgrader : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "[15.0.86.0] Mark the SPS-FeedIdentifier property as AdminEditOnly so it can be replicated by UPRE.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ProfileFeedPropertyReplicationUpgrader);
	}
}
