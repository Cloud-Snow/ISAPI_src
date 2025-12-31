namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies how resources are booked for assignments.</summary>
public enum BookingType
{
	/// <summary>Value=-1. The resource booking type is not specified. This is the default value. This constant is used in place of a DBNull value.</summary>
	NotSpecified,
	/// <summary>Value=0. Resources are booked as "Committed."</summary>
	Committed,
	/// <summary>Value=1. Resources are booked as "Proposed."</summary>
	Proposed
}
