using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Defines properties that handle the association operation between two entities.</summary>
public interface IAssociationOperation : IOperation
{
	/// <summary>Retrieves the association of the operation.</summary>
	/// <returns>The association of the operation.</returns>
	IAssociation Association { get; }

	/// <summary>Gets the source identities of the association operation.</summary>
	/// <returns>The collection of the source identities.</returns>
	IEntityInstanceReferenceCollection Sources { get; }

	/// <summary>Gets the destination identity of association operation.</summary>
	/// <returns>The destination identity.</returns>
	EntityInstanceReference Destination { get; }
}
