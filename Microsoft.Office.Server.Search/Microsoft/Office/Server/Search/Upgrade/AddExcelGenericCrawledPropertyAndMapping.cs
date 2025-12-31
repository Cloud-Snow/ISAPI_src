using System;
using System.Globalization;
using System.Linq;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.24.0")]
internal class AddExcelGenericCrawledPropertyAndMapping : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Add the crawled Excel Generic properties and map to corresponding managed properties.";

	public override void Upgrade()
	{
		string[] array = new string[9] { "XLFormulaCount", "XLFormulaCountRngID", "XLWorksheetCount", "XLWorksheetCountRngID", "XLLinkedWkbkCount", "XLLinkedWkbkCountRngID", "XLLinkedWorkbooksText", "XLDataConnCount", "XLDataConnCountRngID" };
		base.Log.DebugTag(4850712u, string.Format(CultureInfo.InvariantCulture, "Add the crawled Excel Generic properties {0} and map to corresponding managed properties in database '{1}'.", new object[2]
		{
			array.Aggregate(string.Empty, (string props, string next) => props + (string.IsNullOrEmpty(props) ? "" : ", ") + next),
			base.DatabaseSequence.SearchDatabase.FullName
		}));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		string[] array2 = array;
		foreach (string text in array2)
		{
			oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("64AE120F-487D-445A-8D5A-5258F99CB970"), text);
			oOTBSchemaDefinitionOSS.UpgradeManagedProperty(text);
			oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty(text);
		}
	}
}
