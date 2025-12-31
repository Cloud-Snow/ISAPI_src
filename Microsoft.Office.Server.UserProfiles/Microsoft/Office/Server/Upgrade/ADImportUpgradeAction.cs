using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.31.0")]
internal class ADImportUpgradeAction : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add ADImport Tables and Indexes.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ADImportUpgradeAction);
	}
}
