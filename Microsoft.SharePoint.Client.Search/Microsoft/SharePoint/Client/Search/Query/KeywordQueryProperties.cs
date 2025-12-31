using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.KeywordQueryProperties", ServerTypeId = "{8e0ab106-fbfe-43f1-9cb7-329130820f89}")]
public sealed class KeywordQueryProperties : ClientObject
{
	public object this[string key]
	{
		set
		{
			SetQueryPropertyValue(key, QueryUtility.Create(key, value));
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public KeywordQueryProperties(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public void SetQueryPropertyValue(string name, QueryPropertyValue val)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetQueryPropertyValue", new object[2] { name, val });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<QueryPropertyValue> GetQueryPropertyValue(string name)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetQueryPropertyValue", new object[1] { name });
		context.AddQuery(clientAction);
		ClientResult<QueryPropertyValue> clientResult = new ClientResult<QueryPropertyValue>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
