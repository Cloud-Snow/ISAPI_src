using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

[ClientCallableType(Name = "DocumentTemplateType")]
[SubsetCallableType]
internal enum SPDocumentTemplateType
{
	Invalid,
	Word,
	Excel,
	PowerPoint,
	OneNote,
	ExcelForm,
	Max
}
