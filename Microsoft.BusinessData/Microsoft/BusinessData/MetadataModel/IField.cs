namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents a Field object in a View object, which maps to a child TypeDescriptor returned by a MethodInstance object.</summary>
public interface IField
{
	/// <summary>Retrieves the name of the Field object.</summary>
	/// <returns>The name of the field.</returns>
	string Name { get; }

	/// <summary>Determines whether the field contains the localized display name of the Field object.</summary>
	/// <returns>true if the field contains the localized display name; otherwise, false.</returns>
	bool ContainsLocalizedDisplayName { get; }

	/// <summary>Retrieves the localized display name of the Field object.</summary>
	/// <returns>The localized display name.</returns>
	string LocalizedDisplayName { get; }

	/// <summary>Retrieves the TypeDescriptor object that describes this Field object.</summary>
	/// <returns>The type descriptor.</returns>
	ITypeDescriptor TypeDescriptor { get; }

	/// <summary>Retrieves the default display name of the Field object.</summary>
	/// <returns>The default display name.</returns>
	string DefaultDisplayName { get; }
}
