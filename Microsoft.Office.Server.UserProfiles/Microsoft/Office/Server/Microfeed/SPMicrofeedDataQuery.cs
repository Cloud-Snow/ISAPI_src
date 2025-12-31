using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedDataQuery", ServerTypeId = "8ED10755-CC38-4099-875A-8F82D6A62303", ValueObject = true)]
internal class SPMicrofeedDataQuery
{
	[ClientCallable]
	public string Query { get; set; }

	[ClientCallable]
	public string[] ViewFields { get; set; }

	[ClientCallable]
	public bool ViewFieldsOnly { get; set; }

	[ClientCallable]
	public uint ItemLimit { get; set; }

	public bool IncludePrivateData { get; set; }

	internal MicrofeedDataQuery ToClient()
	{
		MicrofeedDataQuery microfeedDataQuery = new MicrofeedDataQuery();
		microfeedDataQuery.Query = Query;
		microfeedDataQuery.ItemLimit = ItemLimit;
		microfeedDataQuery.ViewFields = ViewFields;
		microfeedDataQuery.ViewFieldsOnly = ViewFieldsOnly;
		return microfeedDataQuery;
	}
}
