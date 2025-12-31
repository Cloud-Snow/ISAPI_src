using System;
using System.Data;
using Microsoft.Ceres.Common.Utils;
using Microsoft.Ceres.SearchCore.Admin;
using Microsoft.Ceres.SearchCore.TenantMapping;
using Microsoft.Ceres.SearchCore.TenantMapping.Crawl;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.TenantMapping.TenantMove;

internal class SharepointTenantCrawler : ITenantCrawler
{
	private DataTable crawlHistory;

	private ITenantCrawlStatisticsGenerator statisticsGenerator;

	private ITopologyConfiguration config;

	private IClock clock;

	public SharepointTenantCrawler(IClock clock, DataTable crawlHistory, ITenantCrawlStatisticsGenerator statisticsGenerator, ITopologyConfiguration config)
	{
		this.statisticsGenerator = statisticsGenerator;
		this.crawlHistory = crawlHistory;
		this.clock = clock;
		this.config = config;
	}

	public void RecrawlTenant(Guid tenantId)
	{
	}

	public SearchTenantInfo GetCrawlStateFromStatistics(SearchTenantInfo tenant)
	{
		TenantCrawlStatistics tenantCrawlStatistics = statisticsGenerator.GenerateCrawlStatistics(tenant.TenantId, tenant.CrawlStartedTimestamp);
		SearchTenantInfo searchTenantInfo = new SearchTenantInfo(tenant);
		searchTenantInfo.TimeStamp = clock.UtcNow;
		SearchTenantInfo searchTenantInfo2 = searchTenantInfo;
		if (tenantCrawlStatistics.DocumentsCrawledOk + tenantCrawlStatistics.DocumentsFailedCrawling >= tenantCrawlStatistics.TotalDocumentsStored && tenantCrawlStatistics.DocumentsCrawledOk * 100 / tenantCrawlStatistics.TotalDocumentsStored >= config.PercentageCrawledForMoveSuccess)
		{
			searchTenantInfo2.State = TenantMappingState.Copied;
		}
		return searchTenantInfo2;
	}

	public SearchTenantInfo GetCrawlState(SearchTenantInfo tenant)
	{
		foreach (object row in crawlHistory.Rows)
		{
			DataRow dataRow = (DataRow)row;
			DateTime dateTime = (DateTime)dataRow[CrawlLog.Strings.CrawlEndTime];
			if (dateTime != DateTime.MaxValue && dateTime > tenant.TimeStamp)
			{
				return GetCrawlStateFromStatistics(tenant);
			}
		}
		return tenant;
	}
}
