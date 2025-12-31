using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Discovery;

[ScriptType("SP.Discovery.Case", ServerTypeId = "{df6ac2d8-cd50-4cf4-bc52-f61766f2e005}")]
public class Case : ClientObject
{
	public Case(ClientRuntimeContext context, Web web)
		: this(context, new ObjectPathConstructor(context, "{df6ac2d8-cd50-4cf4-bc52-f61766f2e005}", new object[1] { web }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Case(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public ClientResult<string> GetExportContent(IList<int> sourceIds)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetExportContent", new object[1] { sourceIds });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
