using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.74.0")]
internal class TenantsMigrateO14ActivitiesEnabledUpgrader : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Updates the Tenants table with a MigrateO14ActivitiesEnabled column.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.TenantsMigrateO14ActivitiesEnabledUpgrader);
	}
}
