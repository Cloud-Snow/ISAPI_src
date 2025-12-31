using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.90.0")]
internal class ProfileCapabilitiesPropertyReplicationUpgrader : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Mark the SPS-PersonalSiteCapabilities property as IsEditable so it can be replicated by UPRE.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ProfileCapabilitiesPropertyReplicationUpgrader);
	}
}
