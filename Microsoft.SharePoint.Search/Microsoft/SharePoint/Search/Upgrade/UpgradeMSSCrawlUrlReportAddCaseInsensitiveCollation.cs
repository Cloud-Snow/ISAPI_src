using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.190.0")]
internal class UpgradeMSSCrawlUrlReportAddCaseInsensitiveCollation : SPSearchDatabaseAction
{
	public override string Description => "Upgrade MSSCrawlUrlReport table - add case insensitive collation to nvarchar fields";

	public override void Upgrade()
	{
		base.Log.DebugTag(2474463u, string.Format(CultureInfo.InvariantCulture, "UpgradeMSSCrawlUrlReportAddCaseInsensitiveCollation upgrade on database '{0}'.", new object[1] { base.SearchDatabase.DisplayName }));
		ExecuteSql(SearchGathererSqlScripts.UpgradeMSSCrawlUrlReportAddCaseInsensitiveCollation);
	}
}
