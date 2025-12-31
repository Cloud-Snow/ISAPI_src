using System;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents the metadata fields of a LobSystemstruct.</summary>
public interface ILobSystemStruct : IMetadataStruct
{
	/// <summary>Gets the type of the connection manager.</summary>
	/// <returns>The type of the connection manager.</returns>
	Type ConnectionManagerType { get; }

	/// <summary>Gets the type of the system utility.</summary>
	/// <returns>The type of the system utility.</returns>
	Type SystemUtilityType { get; }

	/// <summary>Gets the type of the system.</summary>
	/// <returns>The type of the system.</returns>
	SystemType SystemType { get; }
}
