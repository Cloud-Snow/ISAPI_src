using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.35.0")]
internal class ADImportPropertyMappingUpgradeAction : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add ADImport Property Mapping Tables and Indexes.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ADImportPropertyMappingUpgradeAction);
	}
}
