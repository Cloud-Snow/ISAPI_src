using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.60.0")]
internal class UpgradeFromOffice14SU2 : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Upgrades database schema from Office14 SU2.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.UpgradeFromOffice14SU2);
	}
}
