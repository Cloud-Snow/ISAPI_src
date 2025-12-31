using Microsoft.BusinessData.MetadataModel.Collections;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents a metadata object. </summary>
public interface IMetadataObject : IMetadataStruct
{
	/// <summary>Returns the properties of this metadata object.</summary>
	/// <returns>The collection of properties of this metadata object.</returns>
	INamedPropertyDictionary GetProperties();

	/// <summary>Determines whether this metadata object contains a localized display name.</summary>
	/// <returns>true if it contains a localized display name; otherwise, false.</returns>
	bool ContainsLocalizedDisplayName();

	/// <summary>Returns the localized display name of this metadata object.</summary>
	/// <returns>The localized display name of this metadata object.</returns>
	string GetLocalizedDisplayName();

	/// <summary>Returns the localized names of this metadata object.</summary>
	/// <returns>The collection of localized names of this metadata object.</returns>
	ILocalizedNameDictionary GetLocalizedNames();

	/// <summary>Returns the default display name of this metadata object.</summary>
	/// <returns>The default display name of this metadata object.</returns>
	string GetDefaultDisplayName();
}
