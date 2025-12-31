using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.173.0")]
internal class UpdateOOTBSchema_TagsMappings : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Updates the OOTB schema to add the mapping between the MetadataAllTagsInfo and Tags.";

	public override void Upgrade()
	{
		base.Log.DebugTag(2457629u, string.Format(CultureInfo.InvariantCulture, "Updates the OOTB schema to add the mapping between the MetadataAllTagsInfo and Tags in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("Tags");
	}
}
