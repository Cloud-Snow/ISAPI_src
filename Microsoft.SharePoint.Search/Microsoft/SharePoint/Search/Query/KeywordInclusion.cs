namespace Microsoft.SharePoint.Search.Query;

/// <summary>Defines the keyword inclusion values.</summary>
public enum KeywordInclusion
{
	/// <summary>Indicates that the query returns only the search results that contain all of the query terms.</summary>
	AllKeywords,
	/// <summary>Indicates that the query returns search results that contain any of the query terms.</summary>
	AnyKeyword
}
