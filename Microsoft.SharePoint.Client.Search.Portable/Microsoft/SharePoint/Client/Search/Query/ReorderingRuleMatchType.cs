namespace Microsoft.SharePoint.Client.Search.Query;

public enum ReorderingRuleMatchType
{
	ResultContainsKeyword,
	TitleContainsKeyword,
	TitleMatchesKeyword,
	UrlStartsWith,
	UrlExactlyMatches,
	ContentTypeIs,
	FileExtensionMatches,
	ResultHasTag,
	ManualCondition
}
