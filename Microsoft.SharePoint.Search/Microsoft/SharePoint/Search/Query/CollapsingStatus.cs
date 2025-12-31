namespace Microsoft.SharePoint.Search.Query;

/// <summary>Defines whether duplicate results are collapsed for Search queries results.</summary>
public enum CollapsingStatus
{
	/// <summary />
	NoCollapsing,
	/// <summary>Specifies that duplicate items in search results are collapsed, meaning that they are grouped together and only the most relevant item is returned in the search results set.</summary>
	DuplicatesCollapsed
}
