using Microsoft.BusinessData.Infrastructure.Throttle;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents an entry point for the run-time functionality.</summary>
public interface IMetadataCatalog
{
	/// <summary>Retrieves a run-time helper implementation that is associated with this catalog.</summary>
	/// <returns>The run-time helper that is associated with the catalog.</returns>
	IRuntimeHelper Helper { get; }

	/// <summary>Gets the currently active execution context.</summary>
	/// <returns>The currently active execution context.</returns>
	IExecutionContext CurrentExecutionContext { get; }

	/// <summary>Gets the entity with the given name and namespace.</summary>
	/// <returns>The required entity. Entity names are case sensitive.</returns>
	/// <param name="namespace">The given namespace. Namespace strings are case sensitive.</param>
	/// <param name="name">The given name.</param>
	IEntity GetEntity(string @namespace, string name);

	/// <summary>Gets the LobSystem object with the given name.</summary>
	/// <returns>The LobSystem object.</returns>
	/// <param name="name">The given name. Name strings are case sensitive.</param>
	ILobSystem GetLobSystem(string name);

	/// <summary>Gets the LobSystem objects with names that match the given wild-carded name.</summary>
	/// <returns>The collection of LobSystem objects.</returns>
	/// <param name="wildcardedName">The given name that uses a wild card.</param>
	INamedLobSystemDictionary GetLobSystems(string wildcardedName);

	/// <summary>Retrieves entities with names that match the given name that uses a wild card.</summary>
	/// <returns>A dictionary of entities that are grouped by namespace.</returns>
	/// <param name="wildcardedName">The name that uses a wild card.</param>
	INamespacedEntityDictionaryDictionary GetEntities(string wildcardedName);

	/// <summary>Retrieves entities with names that match the given name that uses a wild card in the given namespace.</summary>
	/// <returns>A dictionary of entities that uses the entity name as the key.</returns>
	/// <param name="namespace">The given namespace. Namespace strings are case sensitive.</param>
	/// <param name="wildcardedName">The name that uses a wild card.</param>
	INamedEntityDictionary GetEntities(string @namespace, string wildcardedName);

	/// <summary>Creates an execution context.</summary>
	/// <returns>The execution context.</returns>
	IExecutionContext CreateExecutionContext();

	/// <summary>Returns the load controller that is associated with the IMetadataCatalog object.</summary>
	/// <returns>The load controller.</returns>
	ILoadController GetLoadController();
}
