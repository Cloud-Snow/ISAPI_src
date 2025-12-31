namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies the placement of the currency symbol.</summary>
public enum CurrencySymbolPosition
{
	/// <summary>Value=-1. The currency symbol position is not specified. This constant is used in place of a DBNull value.</summary>
	NotSpecified,
	/// <summary>Value=0. Before, no space ($0).</summary>
	Before,
	/// <summary>Value=1. After, no space (0$).</summary>
	After,
	/// <summary>Value=2. Before, with space ($ 0).</summary>
	BeforeWithSpace,
	/// <summary>Value=3. After, with space (0 $).</summary>
	AfterWithSpace
}
