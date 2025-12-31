using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.4.0")]
internal class FebCUSyncRelated : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "All sync-related upgrades up to February CU.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.FebCUSyncRelated);
	}
}
