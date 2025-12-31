using System;

namespace Microsoft.SharePoint.Search.Query;

/// <summary>Defines the result types for Search results.</summary>
[Flags]
[Obsolete("ResultType is obsolete. It's not necessary to specify it for queries and ResultTables have a string ResultTable.TableType instead. Special known values for that string are in class KnownTableTypes.")]
public enum ResultType
{
	/// <summary>No result type is specified.</summary>
	None = 0,
	/// <summary>Specifies the results set that contains the main search results from the content index that matches the search query.</summary>
	RelevantResults = 1,
	Extended = 0x40
}
