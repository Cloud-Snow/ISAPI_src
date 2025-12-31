namespace Microsoft.Office.Word.Server.Conversions;

/// <summary>Represents how the output file should be processed if it already exists at the output location.</summary>
public enum SaveBehavior
{
	/// <summary>Append the file as a new version to the existing document if versioning is turned on. If the output list doesn't have versioning turned on, overwrite the existing file.</summary>
	AppendIfPossible,
	/// <summary>Overwrite the existing file, even if versioning is turned on.</summary>
	AlwaysOverwrite,
	/// <summary>Append the file as a new version to the existing document if versioning is turned on. If the output list doesn't have versioning turned on, fail the conversion.</summary>
	AppendOnly,
	/// <summary>Fail the conversion if the output file already exists.</summary>
	NeverOverwrite
}
