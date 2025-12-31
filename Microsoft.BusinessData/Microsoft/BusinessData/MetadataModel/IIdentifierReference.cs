namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents a reference to an identifier.</summary>
public interface IIdentifierReference
{
	/// <summary>Gets a reference to the Entity object that contains the identifier.</summary>
	/// <returns>A reference to the Entity that contains the identifier.</returns>
	IEntityReference Entity { get; }

	/// <summary>Gets the name of the identifier.</summary>
	/// <returns>The name of the identifier.</returns>
	string Name { get; }
}
