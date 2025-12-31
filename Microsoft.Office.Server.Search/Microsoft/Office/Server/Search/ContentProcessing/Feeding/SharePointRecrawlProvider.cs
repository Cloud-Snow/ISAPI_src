using System;
using System.Data;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.ContentProcessing.Feeding;

internal class SharePointRecrawlProvider : Microsoft.Office.Server.Search.ContentProcessing.Feeding.IRecrawlProvider
{
	private const string SharePointContentSourceName = "SharePoint Content";

	private readonly SearchServiceApplication searchApp;

	public SharePointRecrawlProvider(SearchServiceApplication searchApp)
	{
		this.searchApp = searchApp;
	}

	public int GetFeedsSince(DateTime date)
	{
		int num = 0;
		int sharePointContentSourceId = GetSharePointContentSourceId();
		CrawlLog crawlLog = new CrawlLog(searchApp);
		DataTable crawlHistory = crawlLog.GetCrawlHistory(100, sharePointContentSourceId);
		foreach (DataRow row in crawlHistory.Rows)
		{
			DateTime t = (DateTime)row["CrawlStartTime"];
			if (DateTime.Compare(date, t) <= 0)
			{
				num++;
			}
		}
		ULS.SendTraceTag(5022920u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Monitorable, "Sharepoint crawler feeding provider providing number of feeds attempts {0} since {1}", num, date);
		return num;
	}

	public Microsoft.Office.Server.Search.ContentProcessing.Feeding.RecrawlProgress GetRecrawlProgress(Guid tenantId, DateTime date)
	{
		searchApp.GetRecrawlProgress(tenantId, date, out var totalCount, out var successesSinceTimeStamp, out var errorsSinceTimeStamp);
		ULS.SendTraceTag(5022921u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Monitorable, "Sharepoint crawler feeding provider providing status of tenant {0} since {1}: Total={2}, Success={3}, Failure={4}", tenantId, date, totalCount, successesSinceTimeStamp, errorsSinceTimeStamp);
		Microsoft.Office.Server.Search.ContentProcessing.Feeding.RecrawlProgress recrawlProgress = new Microsoft.Office.Server.Search.ContentProcessing.Feeding.RecrawlProgress();
		recrawlProgress.TotalCount = (ulong)totalCount;
		recrawlProgress.Successes = (ulong)successesSinceTimeStamp;
		recrawlProgress.Failures = (ulong)errorsSinceTimeStamp;
		return recrawlProgress;
	}

	public void RecrawlTenant(Guid tenantId)
	{
		searchApp.RecrawlTenant(tenantId);
	}

	private int GetSharePointContentSourceId()
	{
		Content content = new Content(searchApp);
		foreach (ContentSource contentSource in content.ContentSources)
		{
			if (string.Equals("SharePoint Content", contentSource.Name))
			{
				return contentSource.Id;
			}
		}
		return -1;
	}
}
