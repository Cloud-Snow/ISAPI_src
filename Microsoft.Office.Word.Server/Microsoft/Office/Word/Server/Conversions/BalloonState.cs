namespace Microsoft.Office.Word.Server.Conversions;

/// <summary>Represents how revisions and markup in the output file can be displayed.</summary>
public enum BalloonState
{
	/// <summary>Show all revisions in balloons.</summary>
	AlwaysUse,
	/// <summary>Show all revisions inline with the document text.</summary>
	Inline,
	/// <summary>Show comments and formatting revision in balloons, all other revisions inline with the document text.</summary>
	OnlyCommentsAndFormatting
}
