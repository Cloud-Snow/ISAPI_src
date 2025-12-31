namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies the maximum values and the minimum values for lookup table entities.</summary>
public enum LookupTableConstants
{
	/// <summary>Value=3. The maximum length of any separator in a code mask.</summary>
	MaxSeparatorLength = 3,
	/// <summary>Value=0. The length that is specified for a code mask sequence, if any length is acceptable.</summary>
	AnyLengthSequence = 0,
	/// <summary>Value=1. The minimum length of an outline code value.</summary>
	MinValueLength = 1,
	/// <summary>Value=255. The maximum length of an outline code value.</summary>
	MaxValueLength = 255,
	/// <summary>Value=255. The maximum length of a description on an outline code lookup table item.</summary>
	MaxDescriptionLength = 255,
	/// <summary>Value=1. The minimum number of levels in an outline code.</summary>
	MinLevel = 1,
	/// <summary>Value=255. The maximum number of levels in an outline code.</summary>
	MaxLevel = 255,
	/// <summary>Value=0. Specifies the default lookup table sort order, which is no sort order.</summary>
	NoSortOrder = 0
}
