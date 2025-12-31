namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies the summary roll-up type for a custom field.</summary>
public enum CustomFieldRollupType
{
	NotSpecified,
	/// <summary>Value=0. Maximum.</summary>
	Max,
	/// <summary>Value=1. Minimum.</summary>
	Min,
	/// <summary>Value=2. Count.</summary>
	Count,
	/// <summary>Value=3. Sum.</summary>
	Sum,
	/// <summary>Value=4. Average.</summary>
	Average,
	/// <summary>Value=5. Average sublevel.</summary>
	AverageSublevel,
	/// <summary>Value=6. Count sublevel.</summary>
	CountSublevel,
	/// <summary>Value=7. Count non-summary.</summary>
	CountNonSummary,
	/// <summary>Value=8. Standard deviation.</summary>
	StdDev,
	/// <summary>Value=9. Formula.</summary>
	Formula,
	/// <summary>Value=10. None.</summary>
	None
}
