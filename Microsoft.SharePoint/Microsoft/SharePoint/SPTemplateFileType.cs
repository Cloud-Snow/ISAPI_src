using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the type of file that is created based on the site definition or template.</summary>
[ClientCallableType(Name = "TemplateFileType", ServerTypeId = "{a27c3f63-3162-44dd-915f-fcaf888e8a8b}")]
[SubsetCallableType]
public enum SPTemplateFileType
{
	/// <summary>Indicates a standard Windows SharePoint Services page is created.</summary>
	StandardPage,
	/// <summary>Indicates a Wiki page is created.</summary>
	WikiPage,
	FormPage
}
