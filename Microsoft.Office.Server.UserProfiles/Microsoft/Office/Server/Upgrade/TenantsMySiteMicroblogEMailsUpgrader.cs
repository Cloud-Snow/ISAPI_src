using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.37.0")]
internal class TenantsMySiteMicroblogEMailsUpgrader : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Updates the Tenants table with a MySiteMicroblogEMailsEnabled column.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.TenantsMySiteMicroblogEMailsEnabledUpgrader);
	}
}
