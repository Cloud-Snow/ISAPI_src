using System;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Defines methods and properties that handle offline operations.</summary>
public interface IOperation
{
	/// <summary>Retrieves the unique identifier of the operation.</summary>
	/// <returns>The unique identifier of the operation.</returns>
	int Id { get; }

	/// <summary>Retrieves the status of the operation.</summary>
	/// <returns>The status of the operation.</returns>
	OperationStatus OperationStatus { get; }

	/// <summary>Retrieves the MethodInstanceType value of the operation.</summary>
	/// <returns>The MethodInstanceType value of the operation.</returns>
	MethodInstanceType MethodInstanceType { get; }

	/// <summary>Retrieves the date and time of the operation that was executed last.</summary>
	/// <returns>The date and time of the operation that was executed last.</returns>
	DateTime LastExecuted { get; }

	/// <summary>Retrieves the earliest date or time after which the task should be retried.</summary>
	/// <returns>The earliest date or time after which the task should be retried.</returns>
	DateTime NextRetryAfter { get; }

	/// <summary>Retrieves the last exception thrown when executing the operation.</summary>
	/// <returns>The last exception thrown when executing the operation.</returns>
	Exception LastException { get; }

	/// <summary>Retrieves the count of retries on the operation. </summary>
	/// <returns>The number of retries.</returns>
	int RetryCount { get; }

	/// <summary>Retrieves the external content type of the operation.</summary>
	/// <returns>The external content type of the operation.</returns>
	IEntity Entity { get; }

	/// <summary>Retrieves the external system instance object that the operation is executed against.</summary>
	/// <returns>external system instance object.</returns>
	ILobSystemInstance LobSystemInstance { get; }

	Guid ActivityId { get; }

	/// <summary>Retries the operation.</summary>
	void Retry();

	/// <summary>Cancels a single operation.</summary>
	void CancelSingleOperation();

	/// <summary>Cancels the current operation and all operations that depend on it.</summary>
	void CancelAllDependentOperations();

	/// <summary>Gets the collection of all operations that depend on the current one.</summary>
	/// <returns>The collection of all operations that depend on the current one.</returns>
	IOperationCollection GetDependentOperations();

	/// <summary>Gets the collection of all operations this operation depends on.</summary>
	/// <returns>The collection of all operations that this operation depends on.</returns>
	IOperationCollection GetAllDependencies();

	/// <summary>Gets the collection of operations that this operation is directly dependent on.</summary>
	/// <returns>The collection of operations this operation is directly dependent on.</returns>
	IOperationCollection GetDirectDependencies();
}
