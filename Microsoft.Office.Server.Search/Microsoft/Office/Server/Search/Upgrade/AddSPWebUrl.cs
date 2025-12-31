using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.39.0")]
internal class AddSPWebUrl : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Add SPWebUrl managed property";

	public override void Upgrade()
	{
		string text = "SPWebUrl";
		base.Log.DebugTag(5894876u, string.Format(CultureInfo.InvariantCulture, "Adding managed property '{0}' to database '{1}'.", new object[2]
		{
			text,
			base.DatabaseSequence.SearchDatabase.FullName
		}));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty(text);
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty(text);
	}
}
