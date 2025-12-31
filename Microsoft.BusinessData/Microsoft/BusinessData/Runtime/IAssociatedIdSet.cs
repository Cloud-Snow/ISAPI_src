using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Wraps source identities and a destination identity of a relationship instance that belongs to an association.</summary>
public interface IAssociatedIdSet
{
	/// <summary>Gets the source identity.</summary>
	/// <returns>The source identity.</returns>
	/// <param name="source">The source external content type.</param>
	Identity GetSourceIdentity(IEntity source);

	/// <summary>Gets the destination identity.</summary>
	/// <returns>The destination identity.</returns>
	Identity GetDestinationIdentity();
}
