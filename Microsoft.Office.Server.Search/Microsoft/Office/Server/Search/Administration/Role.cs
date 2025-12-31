namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Specifies the role of the search service.</summary>
public enum Role
{
	/// <summary>Specifies no role. Use this in place of NULL.</summary>
	None,
	/// <summary>Specifies the search index service role.</summary>
	Index,
	/// <summary>Specifies the search query service role.</summary>
	Query,
	/// <summary>Specifies the search index and query service role.</summary>
	IndexQuery
}
