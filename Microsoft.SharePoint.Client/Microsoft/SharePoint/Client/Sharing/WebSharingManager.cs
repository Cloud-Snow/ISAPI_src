using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Client.Sharing;

[ScriptType("SP.Sharing.WebSharingManager", ServerTypeId = "{a187f049-f067-42cd-977b-79e85ea2a9fa}")]
public static class WebSharingManager
{
	[Remote]
	public static ClientResult<bool> CanMemberShare(ClientRuntimeContext context, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{a187f049-f067-42cd-977b-79e85ea2a9fa}", "CanMemberShare", new object[1] { web });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static IList<UserSharingResult> UpdateWebSharingInformation(ClientRuntimeContext context, Web web, IList<UserRoleAssignment> userRoleAssignments, bool sendServerManagedNotification, string customMessage, bool additivePermission, bool allowExternalSharing)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{a187f049-f067-42cd-977b-79e85ea2a9fa}", "UpdateWebSharingInformation", new object[6] { web, userRoleAssignments, sendServerManagedNotification, customMessage, additivePermission, allowExternalSharing });
		context.AddQuery(clientAction);
		IList<UserSharingResult> list = new List<UserSharingResult>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<UserSharingResult>(list));
		return list;
	}
}
