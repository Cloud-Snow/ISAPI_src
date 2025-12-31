using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.172.0")]
internal class UpgradeCrawlPolicy : SPSearchDatabaseAction
{
	public override string Description => "UpgradeCrawlPolicy";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474445u, string.Format(CultureInfo.InvariantCulture, "UpgradeCrawlPolicy changes on database '{0}'.", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql(SearchAdminSqlScripts.UpgradeCrawlPolicy);
	}
}
