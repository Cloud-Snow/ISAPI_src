using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.104.0")]
internal class AddUnifiedGroupSchema : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adds Unified Group schema to the Profile DB.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddUnifiedGroupSchema);
	}
}
