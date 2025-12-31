using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Search.Internal.WebControls;

public enum StatsMode
{
	[Resources("", "", "SearchResults_STOneLine")]
	OneLine,
	[Resources("", "", "SearchResults_STTwoLine")]
	TwoLine
}
