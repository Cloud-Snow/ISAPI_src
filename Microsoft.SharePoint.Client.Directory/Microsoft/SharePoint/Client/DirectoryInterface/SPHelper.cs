using System;

namespace Microsoft.SharePoint.Client.DirectoryInterface;

[ScriptType("SP.Directory.SPHelper", ServerTypeId = "{1e54feb9-52a0-49f7-b464-6b722cf86f94}")]
public static class SPHelper
{
	[Remote]
	public static ClientObjectList<User> GetMembers(ClientRuntimeContext context, Guid groupId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ClientObjectList<User>(context, new ObjectPathStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "GetMembers", new object[1] { groupId }));
	}

	[Remote]
	public static ClientObjectList<User> GetMembersInBatch(ClientRuntimeContext context, Guid groupId, int batchStart, int batchSize)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ClientObjectList<User>(context, new ObjectPathStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "GetMembersInBatch", new object[3] { groupId, batchStart, batchSize }));
	}

	[Remote]
	public static ClientObjectList<User> GetOwners(ClientRuntimeContext context, Guid groupId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ClientObjectList<User>(context, new ObjectPathStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "GetOwners", new object[1] { groupId }));
	}

	[Remote]
	public static ClientObjectList<User> GetOwnersInBatch(ClientRuntimeContext context, Guid groupId, int batchStart, int batchSize)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ClientObjectList<User>(context, new ObjectPathStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "GetOwnersInBatch", new object[3] { groupId, batchStart, batchSize }));
	}

	[Remote]
	public static User GetUser(ClientRuntimeContext context, string principalName)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new User(context, new ObjectPathStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "GetUser", new object[1] { principalName }));
	}

	[Remote]
	public static MembershipResult GetMembership(ClientRuntimeContext context, Guid userId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new MembershipResult(context, new ObjectPathStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "GetMembership", new object[1] { userId }));
	}

	[Remote]
	public static MembershipResult GetMembershipInBatch(ClientRuntimeContext context, Guid userId, int batchStart, int batchSize)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new MembershipResult(context, new ObjectPathStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "GetMembershipInBatch", new object[3] { userId, batchStart, batchSize }));
	}

	[Remote]
	public static ClientResult<bool> IsMemberOf(ClientRuntimeContext context, string principalName, Guid groupId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "IsMemberOf", new object[2] { principalName, groupId });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<GroupMembershipStatus> GetMembershipStatus(ClientRuntimeContext context, string principalName, Guid groupId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "GetMembershipStatus", new object[2] { principalName, groupId });
		context.AddQuery(clientAction);
		ClientResult<GroupMembershipStatus> clientResult = new ClientResult<GroupMembershipStatus>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<bool> AddMember(ClientRuntimeContext context, string principalName, Guid groupId, bool isOwner)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "AddMember", new object[3] { principalName, groupId, isOwner });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<bool> RemoveMember(ClientRuntimeContext context, string principalName, Guid groupId, bool removeOwnerOnly)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "RemoveMember", new object[3] { principalName, groupId, removeOwnerOnly });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static void RemoveExternalMembers(ClientRuntimeContext context, Guid groupId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "RemoveExternalMembers", new object[1] { groupId });
		context.AddQuery(query);
	}

	[Remote]
	public static GroupAndUserStatus GetGroupAndUserStatus(ClientRuntimeContext context, string principalName, Guid groupId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new GroupAndUserStatus(context, new ObjectPathStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "GetGroupAndUserStatus", new object[2] { principalName, groupId }));
	}

	[Remote]
	public static MembersInfo GetMembersInfo(ClientRuntimeContext context, Guid groupId, int rowLimit)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new MembersInfo(context, new ObjectPathStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "GetMembersInfo", new object[2] { groupId, rowLimit }));
	}

	[Remote]
	public static void SyncGroup(ClientRuntimeContext context, Guid groupId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "SyncGroup", new object[1] { groupId });
		context.AddQuery(query);
	}

	[Remote]
	public static void SendJoinRequestEmailToGroupAdmins(ClientRuntimeContext context, Web web, Guid groupId, string userPrincipalName, string userMessage)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "SendJoinRequestEmailToGroupAdmins", new object[4] { web, groupId, userPrincipalName, userMessage });
		context.AddQuery(query);
	}

	[Remote]
	public static void SendAddMemberEmailToGroupAdmins(ClientRuntimeContext context, Web web, Guid groupId, string addedMemberName)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "SendAddMemberEmailToGroupAdmins", new object[3] { web, groupId, addedMemberName });
		context.AddQuery(query);
	}

	[Remote]
	public static ClientResult<string> ProvisionSite(ClientRuntimeContext context, Guid groupId, string siteUrlSuffix)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "ProvisionSite", new object[2] { groupId, siteUrlSuffix });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<bool> CheckAliasAndSiteAvailability(ClientRuntimeContext context, string alias)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "CheckAliasAndSiteAvailability", new object[1] { alias });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<bool> CheckSiteAvailability(ClientRuntimeContext context, string siteUrl)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "CheckSiteAvailability", new object[1] { siteUrl });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static MyGroupsResult GetMyGroups(ClientRuntimeContext context, string logOnName, int offset, int len)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new MyGroupsResult(context, new ObjectPathStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "GetMyGroups", new object[3] { logOnName, offset, len }));
	}

	[Remote]
	public static ClientResult<string> ProvisionPointPublishingPersonalSite(ClientRuntimeContext context, Guid userId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{1e54feb9-52a0-49f7-b464-6b722cf86f94}", "ProvisionPointPublishingPersonalSite", new object[1] { userId });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
