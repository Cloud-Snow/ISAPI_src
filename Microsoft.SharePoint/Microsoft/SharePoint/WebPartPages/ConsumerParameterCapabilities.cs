using System;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Used by a consumer Web part to indicate supported filter parameter capabilities.</summary>
[Flags]
public enum ConsumerParameterCapabilities
{
	/// <summary>Indicates that the consumer supports a single value for the specified parameter. This is the default value; the capability to consume a single parameter value is always implied by all of the other <see cref="T:Microsoft.SharePoint.WebPartPages.ConsumerParameterCapabilities" />.</summary>
	SupportsSingleValue = 0,
	/// <summary>Indicates that the consumer supports the "All" value for the specified parameter.</summary>
	SupportsAllValue = 1,
	/// <summary>Indicates that the consumer supports the "Empty" value for the specified filter parameter.</summary>
	SupportsEmptyValue = 2,
	/// <summary>Indicates that the consumer supports multiple values for the specified filter parameter.</summary>
	SupportsMultipleValues = 4
}
