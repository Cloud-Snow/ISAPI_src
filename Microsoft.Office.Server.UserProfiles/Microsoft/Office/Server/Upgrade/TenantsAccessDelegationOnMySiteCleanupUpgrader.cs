using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.63.0")]
internal class TenantsAccessDelegationOnMySiteCleanupUpgrader : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Updates the Tenants table with a AccessDelegationOnMySiteCleanupEnabled column.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.TenantsAccessDelegationOnMySiteCleanupEnabledUpgrader);
	}
}
