using System;
using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.216.0")]
internal class UnmapPropertiesFromContents : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Unmap crawled properties from Contents";

	public override void Upgrade()
	{
		base.Log.DebugTag(2484235u, string.Format(CultureInfo.InvariantCulture, "{0} in database '{1}'.", new object[2]
		{
			Description,
			base.DatabaseSequence.SearchDatabase.FullName
		}));
		Guid guid = Guid.Parse("49691C90-7E17-101A-A91C-08002B2ECDA9");
		ExecuteSql(Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.SetCrawledPropertyMapToContents(guid, "#9SafeEncoded", isMappedToContents: false));
		Guid propset = Guid.Parse("70EB7A10-55D9-11CF-B75B-00AA0051FE20");
		ExecuteSql(Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.SetCrawledPropertyMapToContents(propset, "2", isMappedToContents: false));
		Guid propset2 = Guid.Parse("B725F130-47EF-101A-A5F1-02608C9EEBAC");
		ExecuteSql(Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.SetCrawledPropertyMapToContents(propset2, "11", isMappedToContents: false));
		Guid guid2 = Guid.Parse("00130329-0000-0130-C000-000000131346");
		ExecuteSql(Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.SetCrawledPropertyMapToContents(guid2, "Item.Path", isMappedToContents: false));
		ExecuteSql(Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.SetCrawledPropertyMapToContents(guid2, "Item.Extension", isMappedToContents: false));
		ExecuteSql(Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.SetCrawledPropertyMapToContents(guid2, "Item.UniqueWebId", isMappedToContents: false));
		ExecuteSql(Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.SetCrawledPropertyMapToContents(guid2, "Item.ParentId", isMappedToContents: false));
		ExecuteSql(Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.SetCrawledPropertyMapToContents(guid2, "ows_PublishingContact", isMappedToContents: false));
		ExecuteSql(Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.SetCrawledPropertyMapToContents(guid2, "ows_PublishingPageLayout", isMappedToContents: false));
		ExecuteSql(Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.SetCrawledPropertyMapToContents(guid2, "EntityNamespace", isMappedToContents: false));
		ExecuteSql(Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.SetCrawledPropertyMapToContents(guid2, "ows_SitemapChangeFrequency", isMappedToContents: false));
		ExecuteSql(Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.SetCrawledPropertyMapToContents(guid2, "EntityName", isMappedToContents: false));
		Guid guid3 = Guid.Parse("012357BD-1113-171D-1F25-292BB0B0B0B0");
		ExecuteSql(Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.SetCrawledPropertyMapToContents(guid3, "3", isMappedToContents: false));
		ExecuteSql(Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.SetCrawledPropertyMapToContents(guid3, "105", isMappedToContents: false));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(guid, "#9SafeEncoded");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(guid2, "Item.Path");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(guid2, "Item.Extension");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(guid2, "Item.UniqueWebId");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(guid2, "Item.ParentId");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(guid2, "ows_PublishingContact");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(guid2, "ows_PublishingPageLayout");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(guid2, "EntityNamespace");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(guid2, "ows_SitemapChangeFrequency");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(guid2, "EntityName");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(guid3, "3");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(guid3, "105");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("64AE120F-487D-445A-8D5A-5258F99CB970"), "MetadataExtractorTitle");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("64AE120F-487D-445A-8D5A-5258F99CB970"), "MetadataExtractorAuthor");
		oOTBSchemaDefinitionOSS.InstallCrawledPropertyCategory(new Guid("E835446C-937B-4492-95F3-D89988B01039"));
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("E835446C-937B-4492-95F3-D89988B01039"), "MetadataExtractorTitle");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("E835446C-937B-4492-95F3-D89988B01039"), "MetadataExtractorAuthor");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("Author");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("ContentExcludeFromSummaries");
	}
}
