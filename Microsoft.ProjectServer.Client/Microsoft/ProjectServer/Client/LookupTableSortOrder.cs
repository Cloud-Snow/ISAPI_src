namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies the sort order for a lookup table.</summary>
public enum LookupTableSortOrder
{
	/// <summary>Value=0. Custom sort; the user specifies the preferred ordering of lookup table values.</summary>
	UserDefined,
	/// <summary>Value=1. Ascending sort; for example, A comes before B.</summary>
	Ascending,
	/// <summary>Value=2. Descending sort; for example, B comes before A.</summary>
	Descending
}
