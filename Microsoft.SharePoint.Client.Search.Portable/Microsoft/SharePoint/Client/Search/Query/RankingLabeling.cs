using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.RankingLabeling", ServerTypeId = "{e2533389-4387-4ebe-8df7-11af5568aed5}")]
public sealed class RankingLabeling : ClientObject
{
	public RankingLabeling(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{e2533389-4387-4ebe-8df7-11af5568aed5}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public RankingLabeling(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public ClientResult<IDictionary<string, int>> GetJudgementsForQuery(string query)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetJudgementsForQuery", new object[1] { query });
		context.AddQuery(clientAction);
		ClientResult<IDictionary<string, int>> clientResult = new ClientResult<IDictionary<string, int>>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void AddJudgment(string userQuery, string url, short labelId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "AddJudgment", new object[3] { userQuery, url, labelId });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<string> NormalizeResultUrl(string url)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "NormalizeResultUrl", new object[1] { url });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
