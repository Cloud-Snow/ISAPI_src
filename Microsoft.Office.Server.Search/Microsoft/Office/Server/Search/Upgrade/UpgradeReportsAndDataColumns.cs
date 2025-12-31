using System;
using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.78.0")]
internal class UpgradeReportsAndDataColumns : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Provisions columns for ReportsAndData.";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455689u, string.Format(CultureInfo.InvariantCulture, "Provision columns for ReportsAndData in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.RemoveVariantTypeColumn(SqlSession);
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("IsData");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("IsReport");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("00130329-0000-0130-C000-000000131346"), "ows_IsData");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("00130329-0000-0130-C000-000000131346"), "IsData");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("00130329-0000-0130-C000-000000131346"), "ows_IsReport");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("00130329-0000-0130-C000-000000131346"), "IsReport");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("IsData");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("IsReport");
	}
}
