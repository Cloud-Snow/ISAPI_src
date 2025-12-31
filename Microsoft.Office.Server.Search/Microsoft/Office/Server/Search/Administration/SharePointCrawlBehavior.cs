namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Specifies crawl settings for a <see cref="T:Microsoft.Office.Server.Search.Administration.SharePointContentSource" /> object.</summary>
public enum SharePointCrawlBehavior
{
	/// <summary>Specifies that the crawler should crawl the entire server and everything within it.</summary>
	CrawlVirtualServers,
	/// <summary>Specifies that the crawler should crawl only particular site collections.</summary>
	CrawlSites
}
