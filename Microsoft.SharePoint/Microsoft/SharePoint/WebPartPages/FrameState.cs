using System;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Specifies the value of the FrameState property.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.PartChromeState instead.")]
public enum FrameState : byte
{
	/// <summary>The Web Part is displayed in its normal state, with title, content, and placement within the page.</summary>
	Normal,
	/// <summary>The Web Part is collapsed so that only the title portion of the frame appears.</summary>
	Minimized
}
