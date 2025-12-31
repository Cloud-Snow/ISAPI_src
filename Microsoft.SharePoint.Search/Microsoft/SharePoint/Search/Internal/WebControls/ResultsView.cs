using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Search.Internal.WebControls;

public enum ResultsView
{
	[Resources("", "", "SearchResults_CRRelevance")]
	Relevance,
	[Resources("", "", "SearchResults_CRDate")]
	Modified_Date
}
