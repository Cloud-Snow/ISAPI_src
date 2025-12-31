using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the size of the preview value for a multiline text field.</summary>
[SubsetCallableType]
public enum SPPreviewValueSize
{
	/// <summary>Specifies Field_Namefield value. as the preview.</summary>
	Small,
	/// <summary>Specifies Field_Namefield value. and one sample sentence as the preview.</summary>
	Medium,
	/// <summary>Specifies Field_Namefield value. and one sample paragraph as the preview.</summary>
	Large,
	/// <summary>Specifies Field_Namefield value. and two sample paragraphs as the preview.</summary>
	ExtraLarge
}
