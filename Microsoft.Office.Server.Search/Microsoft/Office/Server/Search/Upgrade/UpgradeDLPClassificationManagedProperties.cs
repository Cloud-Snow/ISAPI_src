using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.22.0")]
internal class UpgradeDLPClassificationManagedProperties : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Create DLP Classification managed properties";

	public override void Upgrade()
	{
		base.Log.DebugTag(4829911u, string.Format(CultureInfo.InvariantCulture, "Create DLP Classification properties in the topology database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		string[] array = new string[4] { "ClassificationConfidence", "ClassificationCount", "ClassificationLastScan", "ClassificationType" };
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		string[] array2 = array;
		foreach (string text in array2)
		{
			base.Log.DebugTag(4829912u, string.Format(CultureInfo.InvariantCulture, "Upgrading DLP Classification Property '{0}'.", new object[1] { text }));
			oOTBSchemaDefinitionOSS.UpgradeManagedProperty(text);
		}
	}
}
