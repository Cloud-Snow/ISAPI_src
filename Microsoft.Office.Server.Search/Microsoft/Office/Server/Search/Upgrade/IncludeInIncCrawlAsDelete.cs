using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.1.0")]
internal class IncludeInIncCrawlAsDelete : Microsoft.Office.Server.Search.Upgrade.SearchGathererDatabaseAction
{
	public override string Description => "Add column IncludeInIncCrawlAsDelete";

	public override void Upgrade()
	{
		base.Log.DebugTag(3286873u, string.Format(CultureInfo.InvariantCulture, "IncludeInIncCrawlAsDelete on database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchGathererSqlScripts.IncludeInIncCrawlAsDelete);
	}
}
