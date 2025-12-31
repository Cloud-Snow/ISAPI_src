using System;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Specifies the orientation of Web Parts in a <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartZone" /> control.</summary>
[Obsolete("Use System.Web.UI.WebControls.Orientation instead.")]
public enum Orientation
{
	/// <summary>Web Parts will be laid out top to bottom. </summary>
	Vertical,
	/// <summary>Web Parts will be laid out left to right. </summary>
	Horizontal
}
