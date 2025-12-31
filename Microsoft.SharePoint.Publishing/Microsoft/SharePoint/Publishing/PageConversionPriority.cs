using System;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Represents the enumeration that is passed that indicates the priority of a page conversion job.</summary>
[Obsolete("This enum is obsolete - use the specialized Office services instead for conversions", false)]
public enum PageConversionPriority
{
	/// <summary>Specifies to start the job immediately, without waiting for the next scheduled conversion job to start.</summary>
	Immediately,
	/// <summary>Indicates priority order for the individual conversions.</summary>
	High,
	/// <summary>Specifies priority order for the individual conversions.</summary>
	Medium,
	/// <summary>Specifies priority order for the individual conversions.</summary>
	Low
}
