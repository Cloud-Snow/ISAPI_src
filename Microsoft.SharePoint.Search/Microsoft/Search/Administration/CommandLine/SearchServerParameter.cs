using Microsoft.SharePoint.Administration;

namespace Microsoft.Search.Administration.CommandLine;

internal class SearchServerParameter : Parameter
{
	internal SearchServerParameter()
		: base("searchserver", new Field(SPServer.Local.Name, required: false))
	{
	}
}
