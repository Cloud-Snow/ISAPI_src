namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Defines the authority page status values for the <see cref="P:Microsoft.Office.Server.Search.Administration.AuthorityPage.Status" /> property of the <see cref="T:Microsoft.Office.Server.Search.Administration.AuthorityPage" /> class. </summary>
public enum AuthorityPageStatus
{
	/// <summary>The authoritative page has not been initialized.</summary>
	StatusNotInitialized,
	/// <summary>The authoritative page has not been crawled.</summary>
	NotCrawled,
	/// <summary>The authoritative page was crawled successfully.</summary>
	CrawledSuccessfully,
	/// <summary>The authoritative page was crawled, but with errors.</summary>
	CrawledWithErrors
}
