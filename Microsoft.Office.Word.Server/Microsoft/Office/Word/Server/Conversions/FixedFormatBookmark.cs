namespace Microsoft.Office.Word.Server.Conversions;

/// <summary>Represents how bookmarks can be created in fixed format output.</summary>
public enum FixedFormatBookmark
{
	/// <summary>Do not generate bookmarks in the fixed format output.</summary>
	None,
	/// <summary>Convert Word headings into bookmarks in the fixed format output.</summary>
	Headings,
	/// <summary>Convert Word bookmarks into bookmarks in the fixed format output.</summary>
	Bookmarks
}
