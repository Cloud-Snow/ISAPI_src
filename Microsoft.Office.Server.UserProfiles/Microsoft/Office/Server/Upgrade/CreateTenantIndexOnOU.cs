using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.65.0")]
internal class CreateTenantIndexOnOU : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add an index on SynchronizationOU in Tenants table.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.CreateTenantIndexOnOU);
	}
}
