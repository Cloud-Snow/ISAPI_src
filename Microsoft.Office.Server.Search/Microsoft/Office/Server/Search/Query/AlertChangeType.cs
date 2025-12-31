namespace Microsoft.Office.Server.Search.Query;

/// <summary>Represents the types of changes for which a search alert is generated.</summary>
public enum AlertChangeType
{
	/// <summary>Specifies to generate a search alert if at least one new search result matches the search query that was registered as part of the alert subscription. </summary>
	Discovered = 1,
	/// <summary>Specifies to generate a search alert if at least one existing search result that matches the search query that was registered as part of the alert subscription was modified after the last time the alert for the registered search query was generated.</summary>
	Modified,
	/// <summary>Specifies to generate a search alert if either a new result is discovered or an existing result is modified after the last time the alert for the registered search query was generated.</summary>
	DiscoveredOrModified
}
