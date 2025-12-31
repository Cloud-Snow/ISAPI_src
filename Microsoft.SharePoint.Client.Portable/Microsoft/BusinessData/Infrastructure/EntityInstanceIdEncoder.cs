using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.BusinessData.Infrastructure;

[ScriptType("Microsoft.SharePoint.BusinessData.Infrastructure.EntityInstanceIdEncoder", ServerTypeId = "{7b23e667-073d-42e2-b519-2ff52345735a}")]
public static class EntityInstanceIdEncoder
{
	[Remote]
	public static ClientResult<string> EncodeEntityInstanceId(ClientRuntimeContext context, object[] subIdentifiers)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{7b23e667-073d-42e2-b519-2ff52345735a}", "EncodeEntityInstanceId", new object[1] { subIdentifiers });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
