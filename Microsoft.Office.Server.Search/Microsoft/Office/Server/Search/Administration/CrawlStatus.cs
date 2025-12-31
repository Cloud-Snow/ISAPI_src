namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Defines the crawl status values for the <see cref="P:Microsoft.Office.Server.Search.Administration.Content.CrawlStatus" /> method of the <see cref="T:Microsoft.Office.Server.Search.Administration.ContentSource" /> class.</summary>
public enum CrawlStatus
{
	/// <summary>The content source is not being crawled.</summary>
	Idle = 0,
	/// <summary>The crawler is executing a full crawl on the content source.</summary>
	CrawlingFull = 1,
	/// <summary>The content source's crawl is paused.</summary>
	Paused = 2,
	/// <summary />
	Throttled = 3,
	/// <summary>The crawler is recovering from a crawl of the content source.</summary>
	Recovering = 4,
	/// <summary>The crawler is shutting down the content source's crawl.</summary>
	ShuttingDown = 5,
	/// <summary>The crawler is executing an incremental crawl on the content source.</summary>
	CrawlingIncremental = 6,
	/// <summary>The crawler is processing notifications for the content source.</summary>
	ProcessingNotifications = 7,
	/// <summary>The content source's crawl is stopping.</summary>
	CrawlStopping = 8,
	/// <summary>The content source's crawl is being paused.</summary>
	CrawlPausing = 9,
	/// <summary />
	CrawlResuming = 11,
	/// <summary />
	CrawlStarting = 12,
	/// <summary />
	CrawlCompleting = 13
}
