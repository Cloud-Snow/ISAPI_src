using System;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Defines the properties of an entity identifier as well as a method to get the corresponding entity.</summary>
public interface IIdentifier : IMetadataObject, IMetadataStruct
{
	/// <summary>Retrieves the type of the identifier.</summary>
	/// <returns>The type of the identifier.</returns>
	Type IdentifierType { get; }

	/// <summary>Retrieves the ordinal number of the identifier.</summary>
	/// <returns>The ordinal number of the identifier.</returns>
	byte OrdinalNumber { get; }

	/// <summary>Returns the entity identified by this identifier.</summary>
	/// <returns>The entity identified by this identifier.</returns>
	IEntity GetEntity();
}
