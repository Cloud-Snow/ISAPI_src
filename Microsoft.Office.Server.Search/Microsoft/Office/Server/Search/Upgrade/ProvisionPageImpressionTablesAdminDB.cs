using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.6.0")]
internal class ProvisionPageImpressionTablesAdminDB : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Provision page impression tables in admin db";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455523u, string.Format(CultureInfo.InvariantCulture, "Provision page impression tables in admin db '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.ProvisionPageImpressionTables);
	}
}
