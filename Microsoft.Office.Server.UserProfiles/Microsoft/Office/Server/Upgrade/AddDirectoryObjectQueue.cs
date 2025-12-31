using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.107.0")]
internal class AddDirectoryObjectQueue : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adds Generic directory object queue to the Profile DB.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddDirectoryObjectQueue);
	}
}
