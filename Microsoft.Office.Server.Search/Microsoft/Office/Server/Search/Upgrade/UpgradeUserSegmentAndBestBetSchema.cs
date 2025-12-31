using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.63.0")]
internal class UpgradeUserSegmentAndBestBetSchema : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Upgrade schema for Best Bets and User Segments";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455647u, string.Format(CultureInfo.InvariantCulture, "Upgrade schema for Best Bets and User Segments in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.UpgradeUserSegmentAndBestBetSchema);
	}
}
