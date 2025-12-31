using Microsoft.BusinessData.MetadataModel.Collections;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents an association between entities.</summary>
public interface IAssociationGroup : IMetadataObject, IMetadataStruct
{
	bool IsBound { get; }

	IEntityReference DestinationReference { get; }

	IEntityReferenceCollection SourceReferences { get; }

	/// <summary>Returns the destination entity of the association.</summary>
	/// <returns>The destination entity of the association.</returns>
	IEntity GetDestination();

	/// <summary>Returns the collection of Entity Instances of the sources.</summary>
	/// <returns>The collection of Entity Instances of the sources.</returns>
	INamespacedEntityDictionaryDictionary GetSources();

	/// <summary>Returns the navigators of this association.</summary>
	/// <returns>The collection of navigators of this association.</returns>
	INamedAssociationDictionary GetNavigators();

	/// <summary>Returns the reverse navigators of this association.</summary>
	/// <returns>The collection of reverse navigators.</returns>
	INamedAssociationDictionary GetReverseNavigators();

	/// <summary>Returns the Associator of this association, which is an object that implements the IAssociation interface.</summary>
	/// <returns>An object that implements the IAssociation interface.</returns>
	IAssociation GetAssociator();

	/// <summary>Returns the Disassociator of this association, which is an object that implements the IAssociation interface.</summary>
	/// <returns>The Disassociator object of this association.</returns>
	IAssociation GetDisassociator();

	/// <summary>Returns the associated identity enumerators of this association.</summary>
	/// <returns>The associated identity enumerators.</returns>
	/// <param name="source">The source entity.</param>
	IAssociation GetBulkAssociatedIdEnumerator(IEntity source);

	/// <summary>Returns the reverse associated identity enumerators of this association.</summary>
	/// <returns>The reverse associated identity enumerators.</returns>
	IAssociation GetReverseBulkAssociatedIdEnumerator();

	/// <summary>Returns a collection of <see cref="T:Microsoft.BusinessData.MetadataModel.IAssociation" /> objects.</summary>
	/// <returns>A collection of <see cref="T:Microsoft.BusinessData.MetadataModel.IAssociation" /> objects.</returns>
	INamedAssociationDictionary GetBulkNavigators();

	/// <summary>Returns the navigators of this collection of <see cref="T:Microsoft.BusinessData.MetadataModel.IAssociation" /> objects..</summary>
	/// <returns>The navigators of this collection of <see cref="T:Microsoft.BusinessData.MetadataModel.IAssociation" /> objects.</returns>
	INamedAssociationDictionary GetReverseBulkNavigators();

	/// <summary>Determines whether the given association is a reverse association.</summary>
	/// <returns>true if the association is in the group and is reverse; otherwise, false.</returns>
	/// <param name="association">The Association object that implements the IAssociation interface.</param>
	bool IsReverse(IAssociation association);
}
