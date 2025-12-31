using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents an interface that tracks the change information for an item in the cache.</summary>
public interface ICacheChangeInfo
{
	/// <summary>Retrieves a token that represents the number of the change.</summary>
	/// <returns>The change number.</returns>
	long Token { get; }

	/// <summary>Determines whether the deletion of the entity is reported.</summary>
	/// <returns>true if the deletion of the entity delete is reported; otherwise, false.</returns>
	bool IsDeleted { get; }

	/// <summary>Retrieves the identity of the changed item.</summary>
	/// <returns>The identity of the changed item.</returns>
	Identity Identity { get; }

	/// <summary>Gets the entity instance that changed.</summary>
	/// <returns>The entity instance that changed.</returns>
	IOfflineEntityInstance GetOfflineEntityInstance();
}
