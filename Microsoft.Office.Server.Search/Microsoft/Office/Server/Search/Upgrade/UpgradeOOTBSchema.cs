using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.10.0")]
internal class UpgradeOOTBSchema : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Upgrades the OOTB schema";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455555u, string.Format(CultureInfo.InvariantCulture, "Upgrade the OOTB schema in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		Microsoft.Office.Server.Search.Upgrade.SchemaSqlScripts.RemoveVariantTypeColumn(SqlSession);
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.Upgrade();
	}
}
