using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.75.0")]
internal class TenantsNewsFeedEnabledUpgrader3 : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Updates the Tenants table to change the default value of NewsFeedEnabled to 1.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.TenantsNewsFeedEnabledDefaultUpgrader);
	}
}
