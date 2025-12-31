namespace Microsoft.BusinessData.Runtime;

/// <summary>Defines properties that handle the descriptor of a streamable field.</summary>
public interface IStreamableFieldDescriptor
{
	/// <summary>Gets the name of the MethodInstance that opens and returns.</summary>
	/// <returns>Name of the MethodInstance.</returns>
	string StreamAccessorName { get; }

	/// <summary>Gets a description of the contents of the stream.</summary>
	/// <returns>Description of the contents of the stream.</returns>
	string MimeType { get; }

	/// <summary>Informs whether or not a MimeType is defined.</summary>
	/// <returns>true if defined; otherwise, false.</returns>
	bool HasMimeType { get; }
}
