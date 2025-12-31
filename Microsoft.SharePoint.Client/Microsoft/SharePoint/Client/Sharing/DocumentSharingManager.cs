using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Client.Sharing;

[ScriptType("SP.Sharing.DocumentSharingManager", ServerTypeId = "{10c23c0e-cead-4f15-9deb-a0f1d7507495}")]
public static class DocumentSharingManager
{
	[Remote]
	public static RoleDefinition GetRoleDefinition(ClientRuntimeContext context, Role role)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new RoleDefinition(context, new ObjectPathStaticMethod(context, "{10c23c0e-cead-4f15-9deb-a0f1d7507495}", "GetRoleDefinition", new object[1] { role }));
	}

	[Remote]
	public static ClientResult<bool> IsDocumentSharingEnabled(ClientRuntimeContext context, List list)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{10c23c0e-cead-4f15-9deb-a0f1d7507495}", "IsDocumentSharingEnabled", new object[1] { list });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<bool> CanMemberShare(ClientRuntimeContext context, List list)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{10c23c0e-cead-4f15-9deb-a0f1d7507495}", "CanMemberShare", new object[1] { list });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static IList<UserSharingResult> UpdateDocumentSharingInfo(ClientRuntimeContext context, string resourceAddress, IList<UserRoleAssignment> userRoleAssignments, bool validateExistingPermissions, bool additiveMode, bool sendServerManagedNotification, string customMessage, bool includeAnonymousLinksInNotification, bool propagateAcl)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{10c23c0e-cead-4f15-9deb-a0f1d7507495}", "UpdateDocumentSharingInfo", new object[8] { resourceAddress, userRoleAssignments, validateExistingPermissions, additiveMode, sendServerManagedNotification, customMessage, includeAnonymousLinksInNotification, propagateAcl });
		context.AddQuery(clientAction);
		IList<UserSharingResult> list = new List<UserSharingResult>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<UserSharingResult>(list));
		return list;
	}
}
