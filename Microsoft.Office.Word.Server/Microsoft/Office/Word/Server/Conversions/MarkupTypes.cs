using System;

namespace Microsoft.Office.Word.Server.Conversions;

/// <summary>Represents the types of markup that should be visible in the output document.</summary>
/// <remarks>This setting is ignored in non-fixed format output unless Word is configured to read this setting from the document.</remarks>
[Flags]
public enum MarkupTypes
{
	/// <summary>Show comments in the output document.</summary>
	Comments = 1,
	/// <summary>Show ink markup in the output document.</summary>
	Ink = 2,
	/// <summary>Show revisions (insertions, deletions, etc.) in the output document.</summary>
	Text = 4,
	/// <summary>Show formatting revisions in the output document.</summary>
	Formatting = 8
}
