using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("16.0.6.0")]
internal class TenantReadOnlySupport : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add support for tenant read-only state.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.TenantReadOnlySupport);
	}
}
