using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents an interface that defines methods and properties that handle the offline external item.</summary>
public interface IOfflineEntityInstance : IEntityInstance, IInstance, IFieldValueDictionary
{
	/// <summary>Determines whether the external item is authoritative.</summary>
	/// <returns>true if authoritative; otherwise, false.</returns>
	bool IsAuthoritative { get; }

	/// <summary>Retrieves an enumeration of the synchronization status.</summary>
	/// <returns>Returns <see cref="T:Microsoft.BusinessData.Offlining.SynchronizationStatus" />.The enumeration value that indicates the synchronization status.</returns>
	SynchronizationStatus SynchronizationStatus { get; }

	/// <summary>Determines whether the external item has association errors.</summary>
	/// <returns>true if it has association errors; otherwise, false.</returns>
	bool HasAssociationErrors { get; }

	/// <summary>Gets the authoritative data of the current view.</summary>
	/// <returns>The authoritative data of the current view.</returns>
	IEntityInstance GetAuthoritativeData();

	/// <summary>Gets the authoritative data regardless of whether it is valid.</summary>
	/// <returns>The authoritative data.</returns>
	/// <param name="authoritativeDataInformation">If the authoritative data exists, it is returned regardless of whether it is valid. </param>
	IEntityInstance GetAuthoritativeData(out IAuthoritativeDataInformation authoritativeDataInformation);

	/// <summary>Forces a cache refresh of the instance by marking the next refresh time as now.</summary>
	void RequestRefresh();

	/// <summary>Forces a cache refresh of the instance by marking the authoritative data state as obsolete.</summary>
	void MakeObsolete();

	/// <summary>Gets the failed operation.</summary>
	/// <returns>The failed operation.</returns>
	IOperation GetFailedOperation();

	/// <summary>Gets the most recent pending operation, if there is one.</summary>
	/// <returns>The most recent pending operation.</returns>
	IOperation GetLastOperation();

	/// <summary>Gets the association operations where this external item is either the source or target.</summary>
	/// <returns>The association operations.</returns>
	IOperationCollection GetAssociationOperations();

	/// <summary>Gets the collection of the failed association operations.</summary>
	/// <returns>The collection of the failed association operations.</returns>
	IOperationCollection GetFailedAssociationOperations();

	/// <summary>Cancels all the operations of this external item.</summary>
	void CancelAllInstanceOperations();

	/// <summary>Gets an array of conflict data.</summary>
	/// <param name="conflictData">The array of the conflicting data.</param>
	void GetConflictData(out ConflictData[] conflictData);

	/// <summary>Clears the error/conflict in the entity instance and updates it with new values. </summary>
	void ReplaceChanges();
}
