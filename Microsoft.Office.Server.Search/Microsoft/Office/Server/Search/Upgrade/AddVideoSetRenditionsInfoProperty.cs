using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.146.0")]
internal class AddVideoSetRenditionsInfoProperty : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	private const string CrawledPropertyName = "ows_VideoSetRenditionsInfo";

	private const string ManagedPropertyName = "VideoSetRenditionsInfo";

	public override string Description => "Updates the OOTB schema to add the VideoSetRenditionsInfo managed property and corresponding crawled properties and mappings";

	public override void Upgrade()
	{
		base.Log.DebugTag(2457602u, string.Format(CultureInfo.InvariantCulture, "Insert managed property '{0}', crawled property '{1}', and associate them via managed property mappings in database '{2}'.", new object[3]
		{
			"VideoSetRenditionsInfo",
			"ows_VideoSetRenditionsInfo",
			base.DatabaseSequence.SearchDatabase.FullName
		}));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("VideoSetRenditionsInfo");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(Microsoft.Office.Server.Search.Upgrade.UpgradeVideoDefinitionToIncludeFileExtensions.SharePointPropertiesCategory, "ows_VideoSetRenditionsInfo");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("VideoSetRenditionsInfo");
	}
}
