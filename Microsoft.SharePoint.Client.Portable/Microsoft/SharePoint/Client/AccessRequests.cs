using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.AccessRequests", ServerTypeId = "{e7dae9f6-8aa5-4b86-92c8-61941d774c44}")]
public static class AccessRequests
{
	[Remote]
	public static void ChangeRequestStatus(ClientRuntimeContext context, int itemId, int newStatus, string convStr, string permType, int permissionLevel)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{e7dae9f6-8aa5-4b86-92c8-61941d774c44}", "ChangeRequestStatus", new object[5] { itemId, newStatus, convStr, permType, permissionLevel });
		context.AddQuery(query);
	}

	[Remote]
	public static void ChangeRequestStatusBulk(ClientRuntimeContext context, IList<int> requestIds, int newStatus)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{e7dae9f6-8aa5-4b86-92c8-61941d774c44}", "ChangeRequestStatusBulk", new object[2] { requestIds, newStatus });
		context.AddQuery(query);
	}

	[Remote]
	public static void UpdateConversation(ClientRuntimeContext context, int itemId, string convStr, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{e7dae9f6-8aa5-4b86-92c8-61941d774c44}", "UpdateConversation", new object[3] { itemId, convStr, web });
		context.AddQuery(query);
	}
}
