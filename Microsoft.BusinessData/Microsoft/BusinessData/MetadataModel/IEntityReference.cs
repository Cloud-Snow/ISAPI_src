namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents a reference to an Entity object.</summary>
public interface IEntityReference
{
	/// <summary>Gets the namespace of the Entity object.</summary>
	/// <returns>The namespace of the Entity.</returns>
	string Namespace { get; }

	/// <summary>Gets the name of the Entity object.</summary>
	/// <returns>The name of the Entity.</returns>
	string Name { get; }
}
