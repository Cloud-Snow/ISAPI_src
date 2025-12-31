using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.115.0")]
internal class AddDelveFlags : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add a property for storing Delve flags.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddDelveFlags);
	}
}
