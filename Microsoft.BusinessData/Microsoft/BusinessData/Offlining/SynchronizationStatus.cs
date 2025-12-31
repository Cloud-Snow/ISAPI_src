namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents an enumeration that defines data synchronization between the cache and the data source.</summary>
public enum SynchronizationStatus
{
	/// <summary>Specifies the external item has no changes to synchronize to the data source.</summary>
	Unchanged,
	/// <summary>Specifies the external item is updated locally but the changes are not synchronized to the data source.</summary>
	PendingUpdate,
	/// <summary>Specifies the external item was created locally but the changes are not synchronized to the data source.</summary>
	PendingCreate,
	/// <summary>The external item has been deleted locally but the changes have not been synchronized to the data source.</summary>
	PendingDelete,
	/// <summary>Specifies there was a error encountered while synchronizing changes of the external item to the data source.</summary>
	InError,
	/// <summary>Specifies the data in the cache and in the data source are not the same.</summary>
	InConflict,
	/// <summary>The external item needs to be refreshed from the data source.</summary>
	RefreshNeeded
}
