using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>Defines the results sort views that are available for the <see cref="P:Microsoft.Office.Server.Search.WebControls.PeopleCoreResultsWebPart.DefaultPeopleView" /> property of the <see cref="T:Microsoft.Office.Server.Search.WebControls.PeopleCoreResultsWebPart" /> class.</summary>
public enum PeopleResultsView
{
	/// <summary>Sort results by relevance.</summary>
	[Resources("", "", "SearchResults_CRRelevance")]
	Relevance,
	/// <summary>Sort results by social distance.</summary>
	[Resources("", "", "SearchResults_PCRSocialDistance")]
	SocialDistance,
	[Resources("", "", "SearchResults_PCRName")]
	Name
}
