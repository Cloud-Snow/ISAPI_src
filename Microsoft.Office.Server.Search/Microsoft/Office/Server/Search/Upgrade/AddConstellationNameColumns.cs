using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.77.0")]
internal class AddConstellationNameColumns : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Add ConstellationName column to MSSSearchConfigs, MSSSearchTopology, MSSTopologyState Table and Update SearchConfigs and Lease sprocs to include ConstellationName";

	public override void Upgrade()
	{
		base.Log.DebugTag(8943237u, "{0} in database '{1}'.", Description, base.DatabaseSequence.SearchDatabase.FullName);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.AddConstellationNameColumnToConfigs);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.AddConstellationNameColumnToLease);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.AddConstellationNameTypeColumnToTopologyState);
		base.Log.DebugTag(8943238u, "Done updating tables, updating sprocs");
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.UpdateLeaseSprocs);
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.UpdateSearchConfigsSprocs);
	}
}
