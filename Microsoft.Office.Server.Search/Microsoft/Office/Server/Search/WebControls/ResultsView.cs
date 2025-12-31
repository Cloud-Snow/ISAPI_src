using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>Defines the results sort views that are available for the <see cref="P:Microsoft.Office.Server.Search.WebControls.CoreResultsWebPart.View" /> property of the <see cref="P:Microsoft.Office.Server.Search.WebControls.CoreResultsWebPart" /> class.</summary>
public enum ResultsView
{
	/// <summary>Sort results by relevance.</summary>
	[Resources("", "", "SearchResults_CRRelevance")]
	Relevance,
	/// <summary>Sort results by modified date.</summary>
	[Resources("", "", "SearchResults_CRDate")]
	Modified_Date
}
