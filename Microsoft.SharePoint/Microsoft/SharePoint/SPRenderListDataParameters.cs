using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

[ClientCallableType(ServerTypeId = "ae2d69b3-12fa-4ecb-ba76-bba24d51e83d", ValueObject = true, Name = "RenderListDataParameters")]
internal class SPRenderListDataParameters
{
	[ClientCallable]
	public string ViewXml { get; set; }

	[ClientCallable]
	public string Paging { get; set; }

	[ClientCallable]
	public string FolderServerRelativeUrl { get; set; }

	[ClientCallable]
	public SPRenderListDataOptions RenderOptions { get; set; }
}
