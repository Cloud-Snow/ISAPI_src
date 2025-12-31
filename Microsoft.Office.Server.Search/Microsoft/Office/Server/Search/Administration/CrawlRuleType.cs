namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Specifies the crawl rule types which indicate whether the crawl rule is used to include or exclude content items in the content index.</summary>
public enum CrawlRuleType
{
	/// <summary>Specifies that the crawl rule is used to include content in the content index.</summary>
	InclusionRule,
	/// <summary>Specifies that the crawl rule is used to exclude content from the content index.</summary>
	ExclusionRule
}
