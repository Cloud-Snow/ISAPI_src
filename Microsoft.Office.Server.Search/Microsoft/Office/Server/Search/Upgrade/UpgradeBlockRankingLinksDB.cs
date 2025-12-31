using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.4.0")]
internal class UpgradeBlockRankingLinksDB : Microsoft.Office.Server.Search.Upgrade.SearchLinksDatabaseAction
{
	public override string Description => "Adds block placement and clickpredict";

	public override void Upgrade()
	{
		base.Log.DebugTag(2466463u, string.Format(CultureInfo.InvariantCulture, "Add block placement and clickpredict tables in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchLinksSqlScripts.UpgradeBlockRankingLinksDB);
	}
}
