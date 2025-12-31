using System;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Specifies the value of the <see cref="P:Microsoft.SharePoint.WebPartPages.WebPart.FrameType" /> property. </summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.PartChromeType instead.")]
public enum FrameType
{
	/// <summary>No frame. </summary>
	None,
	/// <summary>The standard frame style, which includes a title bar and border.</summary>
	Standard,
	/// <summary>A frame style with a title bar and no border. </summary>
	TitleBarOnly,
	/// <summary>On a <see cref="T:Microsoft.SharePoint.WebPartPages.WebPart" /> class, indicates that the Web Part's frame type is set to the value of the containing <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartZone" />. On a <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartZone" /> class, indicates that Web Parts in the zone default to the standard frame style. </summary>
	Default,
	BorderOnly
}
