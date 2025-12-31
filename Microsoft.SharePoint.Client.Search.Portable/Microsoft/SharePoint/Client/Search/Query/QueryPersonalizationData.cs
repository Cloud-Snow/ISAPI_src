using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.QueryPersonalizationData", ServerTypeId = "{28d79f49-820a-4d51-bb2a-3309b3f4c54d}")]
public sealed class QueryPersonalizationData : ClientObject
{
	public QueryPersonalizationData(ClientRuntimeContext context, string guidUserIdString)
		: this(context, new ObjectPathConstructor(context, "{28d79f49-820a-4d51-bb2a-3309b3f4c54d}", new object[1] { guidUserIdString }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public QueryPersonalizationData(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}
