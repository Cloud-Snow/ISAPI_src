namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents any metadata struct, and includes data fields but excludes behavior and logic.</summary>
public interface IMetadataStruct
{
	/// <summary>Gets the identifier (ID) of the metadata object.</summary>
	/// <returns>The ID of the metadata object.</returns>
	long Id { get; }

	/// <summary>Gets the name of the metadata object.</summary>
	/// <returns>The name of the metadata object.</returns>
	string Name { get; }

	/// <summary>Determines whether the metadata object is cached in memory.</summary>
	/// <returns>true if cached in memory; otherwise, false.</returns>
	bool IsCached { get; }
}
