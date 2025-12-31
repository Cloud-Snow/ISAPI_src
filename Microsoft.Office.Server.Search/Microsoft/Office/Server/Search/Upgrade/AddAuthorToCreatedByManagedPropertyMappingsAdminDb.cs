using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.61.0")]
internal class AddAuthorToCreatedByManagedPropertyMappingsAdminDb : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Update mappings for CreatedBy managed property";

	public override void Upgrade()
	{
		base.Log.DebugTag(7948323u, string.Format(CultureInfo.InvariantCulture, "Updates the OOTB schema for CreatedBy managed property"));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("CreatedBy");
	}
}
