namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents a reference to an association.</summary>
public interface IAssociationReference
{
	/// <summary>Gets a reference to the entity that defines the association.</summary>
	/// <returns>A reference to the entity that defines the association.</returns>
	IEntityReference Entity { get; }

	/// <summary>Gets the name of the association.</summary>
	/// <returns>The name of the association.</returns>
	string Name { get; }
}
