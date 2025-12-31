using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>Defines the Query identifier (ID) values for the queries displayed by the Web Part.</summary>
public enum QueryId
{
	/// <summary>Represents the first query on the results page.</summary>
	[Resources("", "", "SearchResults_Query1")]
	Query1,
	/// <summary>Represents the second query on the results page.</summary>
	[Resources("", "", "SearchResults_Query2")]
	Query2,
	/// <summary>Represents the third query on the results page.</summary>
	[Resources("", "", "SearchResults_Query3")]
	Query3,
	/// <summary>Represents the fourth query on the results page.</summary>
	[Resources("", "", "SearchResults_Query4")]
	Query4,
	/// <summary>Represents the fifth query on the results page.</summary>
	[Resources("", "", "SearchResults_Query5")]
	Query5
}
