using System;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Specifies the kind of path that will be used for the link value specified in the <see cref="P:Microsoft.SharePoint.WebPartPages.ContentEditorWebPart.ContentLink" /> property of the <see cref="T:Microsoft.SharePoint.WebPartPages.ContentEditorWebPart" /> class, the <see cref="P:Microsoft.SharePoint.WebPartPages.PageViewerWebPart.ContentLink" /> property of the <see cref="T:Microsoft.SharePoint.WebPartPages.PageViewerWebPart" /> class, the <see cref="P:Microsoft.SharePoint.WebPartPages.ImageWebPart.ImageLink" /> property of <see cref="T:Microsoft.SharePoint.WebPartPages.ImageWebPart" /> class, and the <see cref="P:Microsoft.SharePoint.WebPartPages.XmlWebPart.XslLink" /> and <see cref="P:Microsoft.SharePoint.WebPartPages.XmlWebPart.XmlLink" /> properties of the <see cref="T:Microsoft.SharePoint.WebPartPages.XmlWebPart" /> class.</summary>
[Flags]
public enum PathPattern
{
	/// <summary>No path.</summary>
	None = 0,
	/// <summary>A file system path to a file.</summary>
	File = 1,
	/// <summary>A file system path to a folder.</summary>
	Folder = 2,
	/// <summary>An absolute URL.</summary>
	URL = 4,
	/// <summary>A relative URL.</summary>
	RelativeURL = 8,
	/// <summary>All possible paths.</summary>
	All = 0xF
}
