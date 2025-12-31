using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Search.Administration;

[ScriptType("Microsoft.SharePoint.Client.Search.Administration.SearchObjectOwner", ServerTypeId = "{e6834c69-54c1-4bfc-9805-4b88406c28bb}")]
public sealed class SearchObjectOwner : ClientObject
{
	public SearchObjectOwner(ClientRuntimeContext context, SearchObjectLevel lowestCurrentLevelToUse)
		: this(context, new ObjectPathConstructor(context, "{e6834c69-54c1-4bfc-9805-4b88406c28bb}", new object[1] { lowestCurrentLevelToUse }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SearchObjectOwner(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}
