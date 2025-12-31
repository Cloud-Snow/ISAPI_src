using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.122.0")]
internal class AddSecondaryMySiteAdmin : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add columns for storing Secondary MySite Admin properties.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddSecondaryMySiteAdmin);
	}
}
