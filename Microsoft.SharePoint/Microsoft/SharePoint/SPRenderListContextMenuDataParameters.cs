using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

[ClientCallableType(ServerTypeId = "775A72C4-6D8F-457F-AD76-D2779CA29921", ValueObject = true, Name = "RenderListContextMenuDataParameters")]
internal class SPRenderListContextMenuDataParameters
{
	[ClientCallable]
	public string Field { get; set; }

	[ClientCallable]
	public string ItemId { get; set; }

	[ClientCallable]
	public string CascDelWarnMessage { get; set; }

	[ClientCallable]
	public string View { get; set; }

	[ClientCallable]
	public string ViewCount { get; set; }

	[ClientCallable]
	public string IsXslView { get; set; }

	[ClientCallable]
	public string IsCSR { get; set; }

	[ClientCallable]
	public string CustomAction { get; set; }

	[ClientCallable]
	public string ID { get; set; }

	[ClientCallable]
	public string RootFolder { get; set; }

	[ClientCallable]
	public string ListViewPageUrl { get; set; }

	[ClientCallable]
	public string OverrideScope { get; set; }

	[ClientCallable]
	public string InplaceSearchQuery { get; set; }

	[ClientCallable]
	public string InplaceFullListSearch { get; set; }
}
