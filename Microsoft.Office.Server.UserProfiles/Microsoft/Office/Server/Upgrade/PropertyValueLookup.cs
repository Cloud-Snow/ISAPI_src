using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.25.0")]
internal class PropertyValueLookup : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add an index for profile value lookups.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.PropertyValueLookup);
	}
}
