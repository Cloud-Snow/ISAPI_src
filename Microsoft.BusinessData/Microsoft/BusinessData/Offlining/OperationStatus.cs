namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents an enumeration that defines the operation status.</summary>
public enum OperationStatus
{
	/// <summary>Specifies the operation succeeded.</summary>
	Succeeded,
	/// <summary>Specifies the operation is in progress.</summary>
	InProgress,
	/// <summary>Specifies the operation failed.</summary>
	Failed,
	/// <summary>Specifies the operation is pending.</summary>
	Pending,
	/// <summary>Specifies the operation is canceled.</summary>
	Canceled,
	/// <summary>Specifies the operation has started a business process on the external system and no results are available.</summary>
	LongRunning
}
