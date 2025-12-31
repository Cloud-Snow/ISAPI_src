using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Search.Internal.WebControls;

public enum SearchSummaryMode
{
	[Resources("", "", "SearchResults_ModeCompact")]
	Compact,
	[Resources("", "", "SearchResults_ModeExtended")]
	Extended
}
