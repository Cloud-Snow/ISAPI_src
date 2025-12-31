using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.14.0")]
internal class UpgradeAnalyticsLinksDBIndexes2 : Microsoft.Office.Server.Search.Upgrade.SearchLinksDatabaseAction
{
	public override string Description => "Upgrades the indexes of the MSSSearchAnalytics table";

	public override void Upgrade()
	{
		base.Log.DebugTag(2466501u, string.Format(CultureInfo.InvariantCulture, "Upgrade indexes for MSSSearchAnalytics table in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchLinksSqlScripts.UpgradeAnalyticsLinksDBIndexes2);
	}
}
