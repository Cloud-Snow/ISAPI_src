using System.Globalization;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.34.0")]
internal class AddRefreshCrawlStatistics : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Upgrade Crawl Statistics table for Office 15";

	public override void Upgrade()
	{
		base.Log.DebugTag(2455617u, string.Format(CultureInfo.InvariantCulture, "Executing upgrade script UpgradeMssCrawlStatistics on database {0}", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.SearchAdminSqlScripts.UpgradeMssCrawlStatistics);
		base.Log.DebugTag(2455618u, "Finished executing upgrade script UpgradeMssCrawlStatistics.");
	}
}
