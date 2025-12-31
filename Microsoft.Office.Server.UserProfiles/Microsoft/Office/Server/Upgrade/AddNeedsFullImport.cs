using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.98.0")]
internal class AddNeedsFullImport : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add a flag to allow per-OU full ADImport.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddNeedsFullImport);
	}
}
