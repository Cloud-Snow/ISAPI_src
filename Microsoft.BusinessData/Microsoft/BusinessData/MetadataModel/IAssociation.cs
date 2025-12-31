using Microsoft.BusinessData.MetadataModel.Collections;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents a relationship between two or more related entities within line-of-business (LOB) systems.</summary>
public interface IAssociation : IMethodInstance, IAccessControlledMetadataObject, IMetadataObject, IMetadataStruct
{
	/// <summary>Gets the association group for this association.</summary>
	/// <returns>The association group.</returns>
	IAssociationGroup AssociationGroup { get; }

	/// <summary>Indicates whether this association has all entity references available.</summary>
	/// <returns>true if the association has all entity references available; otherwise, false.</returns>
	bool IsBound { get; }

	/// <summary>Gets a reference to the destination entity.</summary>
	/// <returns>A reference to the destination entity.</returns>
	IEntityReference DestinationReference { get; }

	/// <summary>Gets the collection of references to source entities.</summary>
	/// <returns>The collection of references to source entities.</returns>
	IEntityReferenceCollection SourceReferences { get; }

	/// <summary>Returns the destination entity of the association.</summary>
	/// <returns>
	///   <see cref="T:Microsoft.BusinessData.MetadataModel.IEntity" />. The destination entity.</returns>
	IEntity GetDestination();

	/// <summary>Returns the source entities in an association.</summary>
	/// <returns>
	///   <see cref="T:Microsoft.BusinessData.MetadataModel.Collections.INamespacedEntityDictionaryDictionary" />. An entity collection object.</returns>
	INamespacedEntityDictionaryDictionary GetSources();
}
