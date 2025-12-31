namespace Microsoft.Office.Word.Server.Conversions;

/// <summary>Represents how revisions and comments can be displayed in the output file.</summary>
/// <remarks>This setting is ignored in non-fixed format output unless Word is configured to read this setting from the document.</remarks>
public enum RevisionState
{
	/// <summary>Show the final view, as though revisions were accepted and comments removed.</summary>
	Final = 0,
	/// <summary>Show the final view, including all revisions and comments.</summary>
	FinalShowingMarkup = 2,
	/// <summary>Show in original view, as though revisions were rejected and comments removed.</summary>
	Original = 1,
	/// <summary>Show the original view, including all revisions and comments.</summary>
	OriginalShowingMarkup = 3
}
