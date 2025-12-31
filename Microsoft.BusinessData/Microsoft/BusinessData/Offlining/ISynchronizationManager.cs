using System;
using System.Collections.Generic;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Contains all public synchronization management methods.</summary>
public interface ISynchronizationManager
{
	/// <summary>Controls the cached-based operations of the user who is logged on. </summary>
	/// <returns>The current value of the property.</returns>
	bool WorkOffline { get; set; }

	/// <summary>Gets the LobSystem instance and populates the cache.</summary>
	/// <param name="view">The view of the instance.</param>
	/// <param name="lobSystemInstance">The LobSystemInstance object.</param>
	/// <param name="identity">The identity of the instance.</param>
	void PopulateCache(IView view, ILobSystemInstance lobSystemInstance, Identity identity);

	/// <summary>Gets the LobSystem instance and populates the cache.</summary>
	/// <param name="entityNamespace">The entity namespace of the instance.</param>
	/// <param name="entityName">The entity name of the instance.</param>
	/// <param name="viewName">The view of the instance.</param>
	/// <param name="lobSystemInstance">The LobSystemInstance object.</param>
	/// <param name="identity">The identity of the instance.</param>
	void PopulateCache(string entityNamespace, string entityName, string viewName, ILobSystemInstance lobSystemInstance, Identity identity);

	/// <summary>Gets the LobSystem instances and populates the cache.</summary>
	/// <param name="thisEntity">The entity to populate.</param>
	/// <param name="filterCollection">The filters to apply.</param>
	/// <param name="finderName">The name of the finder to execute.</param>
	/// <param name="lobSystemInstance">The LobSystemInstance object.</param>
	void PopulateCache(IEntity thisEntity, IFilterCollection filterCollection, string finderName, ILobSystemInstance lobSystemInstance);

	/// <summary>Gets the LobSystem instances and populates the cache.</summary>
	/// <param name="destinationEntity">The destination entity of the association.</param>
	/// <param name="sourceEntityInstances">The source entity instances.</param>
	/// <param name="association">The association to execute.</param>
	/// <param name="filterCollection">The filters to apply.</param>
	/// <param name="lobSystemInstance">The LobSystemInstance object.</param>
	void PopulateCache(IEntity destinationEntity, EntityInstanceCollection sourceEntityInstances, IAssociation association, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance);

	/// <summary>Gets an identity that has both the TemporaryId and the Identifier objects populated with the values that are currently available in the cache.</summary>
	/// <returns>The Identity object that is currently available in the cache.</returns>
	/// <param name="temporaryId">The TemporaryId object known to the cache.</param>
	Identity ResolveIdentity(Guid temporaryId);

	/// <summary>Gets an identity that has both the TemporaryId and the identifier values array populated with the values that are currently available in the cache.</summary>
	/// <returns>The Identity object currently available in the cache.</returns>
	/// <param name="identity">The Identity object known to the cache.</param>
	Identity ResolveIdentity(Identity identity);

	/// <summary>Gets an operation given its identifier (ID).</summary>
	/// <returns>The operation.</returns>
	/// <param name="operationId">The ID of the operation to be read.</param>
	IOperation GetOperation(int operationId);

	/// <summary>Gets all pending operations from the queue.</summary>
	/// <returns>The collection of the pending operations from the queue.</returns>
	IOperationCollection GetOperations();

	/// <summary>Gets the current state of the queue in terms of the number of pending, failed, and completed operations.</summary>
	/// <returns>The progress summary.</returns>
	IProgressSummary GetOperationExecutionSummary();

	/// <summary>Gets all entity instances of a given view that are in error, including conflicts and read errors.</summary>
	/// <returns>The entity instances of a given view that are in error.</returns>
	/// <param name="view">The view of the instances.</param>
	IEnumerator<IEntityInstance> GetAllInstancesInError(IView view);

	/// <summary>Gets all failed operations from the queue, including association errors.</summary>
	/// <returns>The failed operations from the queue.</returns>
	IOperationCollection GetAllOperationsInError();
}
