using System;
using Microsoft.Ceres.SearchCore.TenantMapping.Crawl;

namespace Microsoft.Office.Server.Search.TenantMapping.TenantMove;

internal class SharepointTenantStatisticsGenerator : ITenantCrawlStatisticsGenerator
{
	public TenantCrawlStatistics GenerateCrawlStatistics(Guid tenantId, DateTime startTime)
	{
		TenantCrawlStatistics tenantCrawlStatistics = new TenantCrawlStatistics();
		tenantCrawlStatistics.DocumentsCrawledOk = 0;
		tenantCrawlStatistics.DocumentsFailedCrawling = 0;
		tenantCrawlStatistics.TotalDocumentsStored = 100;
		return tenantCrawlStatistics;
	}
}
