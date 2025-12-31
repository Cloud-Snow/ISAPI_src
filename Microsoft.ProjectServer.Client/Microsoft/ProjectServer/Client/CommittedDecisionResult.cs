namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies whether an item is included in an optimizer function or a planner function for project portfolio analysis.</summary>
public enum CommittedDecisionResult
{
	/// <summary>Value=-1. The committed decision result is not specified. This constant is used in place of a DBNull value.</summary>
	NotSpecified,
	/// <summary>Value=0. The item is forced into the function, regardless of other filters.</summary>
	ForcedIn,
	/// <summary>Value=1. The item is forced out of the function, regardless of other filters.</summary>
	ForcedOut,
	/// <summary>Value=2. The item is not included in the function.</summary>
	CommittedOut,
	/// <summary>Value=3. The item is included in the function.</summary>
	CommittedIn
}
