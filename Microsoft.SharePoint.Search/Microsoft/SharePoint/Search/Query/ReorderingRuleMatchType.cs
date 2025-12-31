using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.Search.Query;

[ClientCallableType(Name = "ReorderingRuleMatchType")]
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
