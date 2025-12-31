namespace Microsoft.SharePoint.Search.Query;

/// <summary>Defines the query authentication types supported in Search.</summary>
public enum QueryAuthenticationType
{
	/// <summary>Specifies that the query uses Windows authentication.</summary>
	NtAuthenticatedQuery,
	/// <summary>Specifies that the query uses pluggable authentication.</summary>
	PluggableAuthenticatedQuery
}
