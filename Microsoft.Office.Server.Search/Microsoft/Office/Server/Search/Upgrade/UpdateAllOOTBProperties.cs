using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.107.0")]
internal class UpdateAllOOTBProperties : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Update all OOTB managed properties.";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455745u, string.Format(CultureInfo.InvariantCulture, "Update all OOTB managed properties in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.Upgrade();
	}
}
