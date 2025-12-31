using System;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>Specifies the type of search results to return for a Enterprise Search search query.</summary>
[Flags]
[Obsolete("ResultType is obsolete. It's not necessary to specify it for queries and ResultTables have a string ResultTable.TableType instead. Special known values for that string are in class KnownTableTypes.")]
public enum ResultType
{
	/// <summary>No result type is specified.</summary>
	None = 0,
	/// <summary>Specifies the results set containing the main search results from the content index matching the search query.</summary>
	RelevantResults = 1,
	/// <summary>Specifies the results set containing best bets matching the search query.</summary>
	SpecialTermResults = 8,
	/// <summary>Specifies the results set containing high-confidence results matching the search query.</summary>
	HighConfidenceResults = 4,
	/// <summary>Specifies the results set containing definitions for keywords matching the search query.</summary>
	DefinitionResults = int.MinValue,
	/// <summary />
	VisualBestBetsResults = 0x10,
	/// <summary />
	RefinementResults = 0x20,
	Extended = 0x40
}
