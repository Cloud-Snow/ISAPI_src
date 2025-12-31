using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>Defines the sort direction values for ordering search results.</summary>
[ClientCallableType(Name = "SortDirection")]
public enum SortDirection
{
	/// <summary>Specifies that the search results are ordered in ascending order. </summary>
	Ascending,
	/// <summary>Specifies that the search results are ordered in descending order.</summary>
	Descending,
	/// <summary />
	FQLFormula
}
