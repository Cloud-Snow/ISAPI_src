using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the format used for URL fields.</summary>
[ClientCallableType(Name = "UrlFieldFormatType", ServerTypeId = "{7A5CDEE8-6380-4dbd-93F6-1E2E625EC05B}")]
[SubsetCallableType]
public enum SPUrlFieldFormatType
{
	/// <summary>Represents an image that serves as a hyperlink. </summary>
	Hyperlink,
	/// <summary>Represents a usual anchor tag.</summary>
	Image
}
