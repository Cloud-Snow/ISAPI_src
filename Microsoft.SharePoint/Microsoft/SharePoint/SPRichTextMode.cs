using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the rich text formatting of a field.</summary>
[SubsetCallableType]
public enum SPRichTextMode
{
	/// <summary>Display plain text, or display rich text with bold, italics, or text alignment. Value = 0.</summary>
	Compatible,
	/// <summary>Display enhanced rich text, including pictures, tables, and hyperlinks. Value = 1.</summary>
	FullHtml,
	/// <summary>Display HTML as XML. Value = 2. This value is not supported by multiline text fields. </summary>
	HtmlAsXml,
	ThemeHtml
}
