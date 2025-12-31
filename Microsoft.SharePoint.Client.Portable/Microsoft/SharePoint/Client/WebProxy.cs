using System;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.WebProxy", ServerTypeId = "{656a77c4-1634-415c-bf85-c6c0cb286e0e}")]
public static class WebProxy
{
	[Remote]
	public static ClientResult<WebResponseInfo> Invoke(ClientRuntimeContext context, WebRequestInfo requestInfo)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient && requestInfo != null)
		{
			if (requestInfo.Url != null && !Uri.TryCreate(requestInfo.Url, UriKind.Absolute, out var _))
			{
				throw ClientUtility.CreateArgumentException("requestInfo.Url");
			}
			if (requestInfo.Url != null && requestInfo.Url.Length > 255)
			{
				throw ClientUtility.CreateArgumentException("requestInfo.Url");
			}
			if (requestInfo.Method != null && requestInfo.Method.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("requestInfo.Method");
			}
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{656a77c4-1634-415c-bf85-c6c0cb286e0e}", "Invoke", new object[1] { requestInfo });
		context.AddQuery(clientAction);
		ClientResult<WebResponseInfo> clientResult = new ClientResult<WebResponseInfo>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
