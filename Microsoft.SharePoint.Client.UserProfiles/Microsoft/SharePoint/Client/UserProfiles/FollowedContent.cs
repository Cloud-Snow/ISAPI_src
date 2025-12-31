using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.UserProfiles;

[ScriptType("SP.UserProfiles.FollowedContent", ServerTypeId = "{d4b5e80e-3c1b-4153-a37f-bef19b3ba1bb}")]
public class FollowedContent : ClientObject
{
	[Remote]
	public string FollowedDocumentsUrl
	{
		get
		{
			CheckUninitializedProperty("FollowedDocumentsUrl");
			return (string)base.ObjectData.Properties["FollowedDocumentsUrl"];
		}
	}

	[Remote]
	public string FollowedSitesUrl
	{
		get
		{
			CheckUninitializedProperty("FollowedSitesUrl");
			return (string)base.ObjectData.Properties["FollowedSitesUrl"];
		}
	}

	public FollowedContent(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{d4b5e80e-3c1b-4153-a37f-bef19b3ba1bb}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public FollowedContent(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "FollowedDocumentsUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FollowedDocumentsUrl"] = reader.ReadString();
			break;
		case "FollowedSitesUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FollowedSitesUrl"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public ClientResult<bool> HasGroupMembershipChangedAndSyncChanges()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "HasGroupMembershipChangedAndSyncChanges", null);
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void UpdateFollowedGroupForUser(string contextUri, Guid groupId, string loginName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UpdateFollowedGroupForUser", new object[3] { contextUri, groupId, loginName });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<FollowResult> Follow(string url, FollowedItemData data)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Follow", new object[2] { url, data });
		context.AddQuery(clientAction);
		ClientResult<FollowResult> clientResult = new ClientResult<FollowResult>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<FollowResult> SetItemPinState(string uri, Guid groupId, int pinState)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "SetItemPinState", new object[3] { uri, groupId, pinState });
		context.AddQuery(clientAction);
		ClientResult<FollowResult> clientResult = new ClientResult<FollowResult>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<FollowResult> FollowItem(FollowedItem item)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "FollowItem", new object[1] { item });
		context.AddQuery(clientAction);
		ClientResult<FollowResult> clientResult = new ClientResult<FollowResult>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void StopFollowing(string url)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "StopFollowing", new object[1] { url });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<bool> IsFollowed(string url)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "IsFollowed", new object[1] { url });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<FollowedStatus> GetFollowedStatus(string url)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetFollowedStatus", new object[1] { url });
		context.AddQuery(clientAction);
		ClientResult<FollowedStatus> clientResult = new ClientResult<FollowedStatus>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<FollowedItem> GetItem(string url)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetItem", new object[1] { url });
		context.AddQuery(clientAction);
		ClientResult<FollowedItem> clientResult = new ClientResult<FollowedItem>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<FollowedItem[]> GetItems(FollowedContentQueryOptions options, int subtype)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetItems", new object[2] { options, subtype });
		context.AddQuery(clientAction);
		ClientResult<FollowedItem[]> clientResult = new ClientResult<FollowedItem[]>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<FollowedItem[]> GetGroups(int rowLimit)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetGroups", new object[1] { rowLimit });
		context.AddQuery(clientAction);
		ClientResult<FollowedItem[]> clientResult = new ClientResult<FollowedItem[]>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void UpdateData(string url, FollowedItemData data)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UpdateData", new object[2] { url, data });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<FollowedItem> RefreshFollowedItem(FollowedItem item)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "RefreshFollowedItem", new object[1] { item });
		context.AddQuery(clientAction);
		ClientResult<FollowedItem> clientResult = new ClientResult<FollowedItem>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<FollowedItem> FindAndUpdateFollowedGroup(Guid groupId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "FindAndUpdateFollowedGroup", new object[1] { groupId });
		context.AddQuery(clientAction);
		ClientResult<FollowedItem> clientResult = new ClientResult<FollowedItem>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<FollowedItem> FindAndUpdateFollowedItem(string url)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "FindAndUpdateFollowedItem", new object[1] { url });
		context.AddQuery(clientAction);
		ClientResult<FollowedItem> clientResult = new ClientResult<FollowedItem>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
