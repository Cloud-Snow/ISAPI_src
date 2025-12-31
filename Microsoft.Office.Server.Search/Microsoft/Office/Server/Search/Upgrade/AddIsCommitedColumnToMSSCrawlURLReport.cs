using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.2.0")]
internal class AddIsCommitedColumnToMSSCrawlURLReport : Microsoft.Office.Server.Search.Upgrade.SearchGathererDatabaseAction
{
	public override string Description => "Add 'IsCommitted' bit column to the MSSCrawlURLReport table.";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474249u, string.Format(CultureInfo.InvariantCulture, "Add 'IsCommitted' bit column to the MSSCrawlURLReport table on database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchGathererSqlScripts.AddIsCommittedColumnToMSSCrawlURLReportCmdString);
	}
}
