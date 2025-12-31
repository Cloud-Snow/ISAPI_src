using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.19.0")]
internal class RemoveWSSSyncTables : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Clean up the WSS profile synchronization tables.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.RemoveWSSSyncTables);
	}
}
