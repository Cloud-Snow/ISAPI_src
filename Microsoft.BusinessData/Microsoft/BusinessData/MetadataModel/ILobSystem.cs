using Microsoft.BusinessData.MetadataModel.Collections;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Defines the properties and methods that handle an LobSystem object.</summary>
public interface ILobSystem : IMetadataObject, ILobSystemStruct, IMetadataStruct
{
	/// <summary>Retrieves the Catalog that this ILobSystem object is coming from.</summary>
	/// <returns>The Catalog that this ILobSystem object is coming from.</returns>
	IMetadataCatalog Catalog { get; }

	/// <summary>Returns the instances of this LobSystem object.</summary>
	/// <returns>The collection of LobSystem instances.</returns>
	INamedLobSystemInstanceDictionary GetLobSystemInstances();

	/// <summary>Returns the data classes of this LobSystem object.</summary>
	/// <returns>The collection of the data classes.</returns>
	INamespacedDataClassDictionaryDictionary GetDataClasses();

	/// <summary>Returns the entities that belong to this Lob system.</summary>
	/// <returns>The collection of the entities.</returns>
	INamespacedEntityDictionaryDictionary GetEntities();
}
