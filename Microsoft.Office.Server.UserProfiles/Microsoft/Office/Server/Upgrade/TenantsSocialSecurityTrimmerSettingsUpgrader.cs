using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.1.0")]
internal class TenantsSocialSecurityTrimmerSettingsUpgrader : Microsoft.Office.Server.Upgrade.SocialDatabaseAction
{
	public override string Description => "Add social security trimmer settings tables.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.TenantsSocialSecurityTrimmerSettingsUpgrader);
	}
}
