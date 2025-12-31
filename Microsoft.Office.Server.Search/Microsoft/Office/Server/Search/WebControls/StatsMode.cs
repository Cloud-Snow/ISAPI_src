using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>Specifies the statistics display mode for the search control Web Part.</summary>
public enum StatsMode
{
	/// <summary>Displays statistics on one line.</summary>
	[Resources("", "", "SearchResults_STOneLine")]
	OneLine,
	/// <summary>Displays statistics on two lines.</summary>
	[Resources("", "", "SearchResults_STTwoLine")]
	TwoLine
}
