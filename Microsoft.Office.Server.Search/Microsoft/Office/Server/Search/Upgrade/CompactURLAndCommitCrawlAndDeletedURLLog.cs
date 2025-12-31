using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.6.0")]
internal class CompactURLAndCommitCrawlAndDeletedURLLog : Microsoft.Office.Server.Search.Upgrade.SearchGathererDatabaseAction
{
	public override string Description => "Increasing the length of the compact URL, adding a new column CommitSecurityCrawlID and Modify logging infrastructure for Deleted URLs";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474253u, string.Format(CultureInfo.InvariantCulture, "Compact URL, Commit SecurityCrawlID and Crawl URL log changes '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchGathererSqlScripts.CompactURLAndCommitSecurityCrawlAndDeletedURLLogChange);
	}
}
