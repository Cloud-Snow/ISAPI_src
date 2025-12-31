using System;
using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.3.0")]
internal class AddAccessUrlCrawledPropertyAndMapping : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Add the crawled property containing the Access URL and map it to the CrawlUrl managed property.";

	public override void Upgrade()
	{
		base.Log.DebugTag(2888599u, string.Format(CultureInfo.InvariantCulture, "Add the crawled property containing the Access URL and map it to the CrawlUrl managed property in database {0}.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(Guid.Parse("00020329-0000-0000-C000-000000000046"), "2147418090");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("CrawlUrl");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("CrawlUrl");
	}
}
