using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("14.0.5.0")]
internal sealed class EnsureSearchServiceCrawlLogTimerJobs : Microsoft.Office.Server.Search.Upgrade.EnsureSearchDatabaseActionBase
{
	public override void Upgrade()
	{
		SearchServiceApplication searchApplication = base.SearchApplication;
		base.Log.DebugTag(2474270u, "Registering Crawl Report Cleanup JobDefinition for search services application '{0}'.", searchApplication.Name);
		Microsoft.Office.Server.Search.Administration.CrawlReportCleanupJobDefinition.EnsureJob(searchApplication);
	}
}
