using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.10.0")]
internal class AddSPOIndexTypeAndSPOIndexName : Microsoft.Office.Server.Search.Upgrade.SearchGathererDatabaseAction
{
	public override string Description => "Add SPOIndexType and SPOIndexName to MSSCrawlURL";

	public override void Upgrade()
	{
		base.Log.DebugTag(7619917u, string.Format(CultureInfo.InvariantCulture, "Adding SPOIndexType and SPOIndexName to MSSCrawlURL '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchGathererSqlScripts.AddSPOIndexTypeAndSPOIndexName);
	}
}
