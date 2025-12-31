using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.195.0")]
internal class ClusteredIndexesForSQLAzureCompliance_WSS : SPSearchDatabaseAction
{
	public override string Description => "Add clustered indexes for SQL Azure compliance";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474496u, string.Format(CultureInfo.InvariantCulture, "Add clustered indexes for SQL Azure compliance changes on database '{0}'", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql(SearchGathererSqlScripts.ClusteredIndexesGathererDBForSQLAzureCompliance + " " + SearchAdminSqlScripts.ClusteredIndexesAdminDBForSQLAzureCompliance);
	}
}
