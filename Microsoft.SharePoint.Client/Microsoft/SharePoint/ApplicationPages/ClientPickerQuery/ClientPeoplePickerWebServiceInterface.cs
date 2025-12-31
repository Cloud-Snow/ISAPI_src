using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.ApplicationPages.ClientPickerQuery;

[ScriptType("SP.UI.ApplicationPages.ClientPeoplePickerWebServiceInterface", ServerTypeId = "{de2db963-8bab-4fb4-8a58-611aebc5254b}")]
public static class ClientPeoplePickerWebServiceInterface
{
	[Remote]
	public static ClientResult<string> ClientPeoplePickerSearchUser(ClientRuntimeContext context, ClientPeoplePickerQueryParameters queryParams)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{de2db963-8bab-4fb4-8a58-611aebc5254b}", "ClientPeoplePickerSearchUser", new object[1] { queryParams });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<string> ClientPeoplePickerResolveUser(ClientRuntimeContext context, ClientPeoplePickerQueryParameters queryParams)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{de2db963-8bab-4fb4-8a58-611aebc5254b}", "ClientPeoplePickerResolveUser", new object[1] { queryParams });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
