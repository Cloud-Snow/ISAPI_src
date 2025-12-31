using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.42.0")]
internal class AddCrawlStoreRebalancingChangeID : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Add a change ID column to the crawl store rebalancer state table.";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455626u, string.Format(CultureInfo.InvariantCulture, "Add a change ID column to the crawl store rebalancer state table in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.AddCrawlStoreRebalancingChangeID);
	}
}
