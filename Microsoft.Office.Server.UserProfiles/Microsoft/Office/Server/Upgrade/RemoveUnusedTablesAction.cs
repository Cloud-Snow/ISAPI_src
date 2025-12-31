using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.71.0")]
internal class RemoveUnusedTablesAction : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Remove several unused tables.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.RemoveUnusedTables);
	}
}
