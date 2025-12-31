using System;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.ServerSettings", ServerTypeId = "{adfa7b3e-a27c-4288-9b6c-a8ea51bf082d}")]
public static class ServerSettings
{
	[Remote]
	public static ClientObjectList<AlternateUrl> GetAlternateUrls(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ClientObjectList<AlternateUrl>(context, new ObjectPathStaticMethod(context, "{adfa7b3e-a27c-4288-9b6c-a8ea51bf082d}", "GetAlternateUrls", null));
	}

	[Remote]
	public static ClientResult<Language[]> GetGlobalInstalledLanguages(ClientRuntimeContext context, int compatibilityLevel)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{adfa7b3e-a27c-4288-9b6c-a8ea51bf082d}", "GetGlobalInstalledLanguages", new object[1] { compatibilityLevel });
		context.AddQuery(clientAction);
		ClientResult<Language[]> clientResult = new ClientResult<Language[]>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<bool> IsSharePointOnline(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{adfa7b3e-a27c-4288-9b6c-a8ea51bf082d}", "IsSharePointOnline", null);
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
