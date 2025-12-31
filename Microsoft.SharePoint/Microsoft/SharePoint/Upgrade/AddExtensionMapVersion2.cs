using Microsoft.SharePoint.Utilities.Sql;

namespace Microsoft.SharePoint.Upgrade;

[TargetSchemaVersion(BreaksSerialization = false, Schema = "16.0.1.0")]
internal class AddExtensionMapVersion2 : SPConfigurationDatabaseAction
{
	public override string Description => "Add a version column to extension map";

	protected override ISchemaUpgradeAction SchemaUpgradeActionDelegate => SPConfigDBSqlSchema.AddVersionColumn();
}
