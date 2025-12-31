using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.39.0")]
internal class ADImportConstantPropertyMappingUpgradeAction : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Add ADImport Constant Property Mapping Tables and Indexes.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.ADImportConstantPropertyMappingUpgradeAction);
	}
}
