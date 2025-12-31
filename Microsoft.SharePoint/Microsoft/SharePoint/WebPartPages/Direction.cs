using System;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Specifies the language direction for the <see cref="P:Microsoft.SharePoint.WebPartPages.WebPart.Dir" /> property of a Web Part.</summary>
[Obsolete("Use System.Web.UI.WebControls.ContentDirection instead.")]
public enum Direction
{
	/// <summary>Use the site language direction.</summary>
	Default,
	/// <summary>The language direction of content text and frame title bar is left to right. </summary>
	LeftToRight,
	/// <summary>The language direction of content text and frame title bar is right to left.</summary>
	RightToLeft
}
