using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.82.0")]
internal class AddWSSSyncTables : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Recreate the WSS profile synchronization tables for O14 backwards compatibility.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddWSSSyncTables);
	}
}
