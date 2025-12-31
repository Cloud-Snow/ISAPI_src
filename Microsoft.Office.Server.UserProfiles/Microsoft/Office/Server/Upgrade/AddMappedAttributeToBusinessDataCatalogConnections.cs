using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.11.0")]
internal class AddMappedAttributeToBusinessDataCatalogConnections : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Adds a new MappedAttribute column to BusinessDataCatalogConnections.";

	public override void Upgrade()
	{
		ExecuteSql(Microsoft.Office.Server.Upgrade.UserProfileActionSqlScripts.AddMappedAttributeToBusinessDataCatalogConnections);
	}
}
