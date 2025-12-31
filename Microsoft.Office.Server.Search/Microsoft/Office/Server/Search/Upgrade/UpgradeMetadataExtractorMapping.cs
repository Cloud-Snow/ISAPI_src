using System;
using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.8.0")]
internal class UpgradeMetadataExtractorMapping : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Create crawled properties for MetadataExtractor and update mappings for Title and Author.";

	public override void Upgrade()
	{
		base.Log.DebugTag(4333899u, string.Format(CultureInfo.InvariantCulture, "Creating crawled properties for MetadataExtractor in database '{0}', and mapping them to Managed Properties Title and Author.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("64AE120F-487D-445A-8D5A-5258F99CB970"), "MetadataExtractorTitle");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("64AE120F-487D-445A-8D5A-5258F99CB970"), "MetadataExtractorAuthor");
		oOTBSchemaDefinitionOSS.InstallCrawledPropertyCategory(new Guid("E835446C-937B-4492-95F3-D89988B01039"));
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("E835446C-937B-4492-95F3-D89988B01039"), "MetadataExtractorTitle");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("E835446C-937B-4492-95F3-D89988B01039"), "MetadataExtractorAuthor");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("Title");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("Author");
	}
}
