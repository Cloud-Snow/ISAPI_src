using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.189.0")]
internal class UpgradeMSSCrawlUrlChanges_AddNonclusteredIndexDocID : SPSearchDatabaseAction
{
	public override string Description => "Upgrade MSSCrawlUrlChanges Add Nonclustered Index DocID";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474462u, string.Format(CultureInfo.InvariantCulture, "UpgradeMSSCrawlUrlChanges_AddNonclusteredIndexDocID upgrade on database '{0}'", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql(SearchGathererSqlScripts.UpgradeMSSCrawlUrlChanges_AddNonclusteredIndexDocID);
	}
}
