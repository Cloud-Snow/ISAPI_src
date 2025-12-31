using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.24.0")]
internal class CreateSearchTopologyDatabase : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Create Tables for Search Topology";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455575u, string.Format(CultureInfo.InvariantCulture, "Create Tables for Search Topology '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.CreateSearchTopologyTables);
	}
}
