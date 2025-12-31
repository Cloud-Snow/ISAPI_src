using System;
using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.60.0")]
internal class AddHideFromDelvePropertyAdminDb : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	private const string ManagedPropertyName = "HideFromDelve";

	private const string CrawledPropertyName = "ows_HideFromDelve";

	private static Guid SharePointPropertiesCategory = new Guid("00130329-0000-0130-C000-000000131346");

	public override string Description => "Updates the OOTB schema to add the HideFromDelve managed property.";

	public override void Upgrade()
	{
		base.Log.DebugTag(7905369u, string.Format(CultureInfo.InvariantCulture, "Insert managed property '{0}'", new object[1] { "HideFromDelve" }));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("HideFromDelve");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(SharePointPropertiesCategory, "ows_HideFromDelve");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("HideFromDelve");
	}
}
