using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedManager", ServerTypeId = "{c6354be0-d3cb-41bd-b3b5-a059f6ad6bf3}")]
public sealed class MicrofeedManager : ClientObject
{
	[Remote]
	public MicroBlogEntity CurrentUser
	{
		get
		{
			CheckUninitializedProperty("CurrentUser");
			return (MicroBlogEntity)base.ObjectData.Properties["CurrentUser"];
		}
	}

	[Remote]
	public bool IsFeedActivityPublic
	{
		get
		{
			CheckUninitializedProperty("IsFeedActivityPublic");
			return (bool)base.ObjectData.Properties["IsFeedActivityPublic"];
		}
	}

	[Remote]
	public string StaticThreadLink
	{
		get
		{
			CheckUninitializedProperty("StaticThreadLink");
			return (string)base.ObjectData.Properties["StaticThreadLink"];
		}
	}

	public MicrofeedManager(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{c6354be0-d3cb-41bd-b3b5-a059f6ad6bf3}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public MicrofeedManager(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "CurrentUser":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CurrentUser"] = reader.Read<MicroBlogEntity>();
			break;
		case "IsFeedActivityPublic":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsFeedActivityPublic"] = reader.ReadBoolean();
			break;
		case "StaticThreadLink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StaticThreadLink"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public ClientResult<MicrofeedThread> Post(MicrofeedPostOptions postOptions)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Post", new object[1] { postOptions });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedThread> clientResult = new ClientResult<MicrofeedThread>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<MicrofeedThread> PostReply(string postIdentifier, MicrofeedPostOptions postReplyOptions)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "PostReply", new object[2] { postIdentifier, postReplyOptions });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedThread> clientResult = new ClientResult<MicrofeedThread>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<MicrofeedThread> DeleteById(string postIdentifier)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "DeleteById", new object[1] { postIdentifier });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedThread> clientResult = new ClientResult<MicrofeedThread>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<MicrofeedThread> LockThreadById(string threadIdentifier)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "LockThreadById", new object[1] { threadIdentifier });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedThread> clientResult = new ClientResult<MicrofeedThread>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<MicrofeedThread> UnLockThreadById(string threadIdentifier)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "UnLockThreadById", new object[1] { threadIdentifier });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedThread> clientResult = new ClientResult<MicrofeedThread>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<MicrofeedThreadCollection> GetMyPublishedFeed(MicrofeedRetrievalOptions feedOptions, MicrofeedPublishedFeedType typeOfPubFeed, bool ShowPublicView)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetMyPublishedFeed", new object[3] { feedOptions, typeOfPubFeed, ShowPublicView });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedThreadCollection> clientResult = new ClientResult<MicrofeedThreadCollection>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<MicrofeedThreadCollection> GetPublishedFeed(string feedOwner, MicrofeedRetrievalOptions feedOptions, MicrofeedPublishedFeedType typeOfPubFeed)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetPublishedFeed", new object[3] { feedOwner, feedOptions, typeOfPubFeed });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedThreadCollection> clientResult = new ClientResult<MicrofeedThreadCollection>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<MicrofeedThread> GetThread(string postIdentifier)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetThread", new object[1] { postIdentifier });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedThread> clientResult = new ClientResult<MicrofeedThread>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<MicrofeedThreadCollection> GetMyConsolidatedFeed(MicrofeedRetrievalOptions feedOptions)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetMyConsolidatedFeed", new object[1] { feedOptions });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedThreadCollection> clientResult = new ClientResult<MicrofeedThreadCollection>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<MicrofeedThreadCollection> GetMyCategoricalFeed(MicrofeedRetrievalOptions feedOptions)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetMyCategoricalFeed", new object[1] { feedOptions });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedThreadCollection> clientResult = new ClientResult<MicrofeedThreadCollection>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void UnsubscribeFromEMail(string postIdentifier)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UnsubscribeFromEMail", new object[1] { postIdentifier });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<MicrofeedThread> Like(string postIdentifier)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Like", new object[1] { postIdentifier });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedThread> clientResult = new ClientResult<MicrofeedThread>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<MicrofeedThread> UnLike(string postIdentifier)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "UnLike", new object[1] { postIdentifier });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedThread> clientResult = new ClientResult<MicrofeedThread>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<int> GetUnreadMentionsCount()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetUnreadMentionsCount", null);
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<MicrofeedStatusCode> ClearUnreadMentionsCount()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ClearUnreadMentionsCount", null);
		context.AddQuery(clientAction);
		ClientResult<MicrofeedStatusCode> clientResult = new ClientResult<MicrofeedStatusCode>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<MicrofeedStatusCode> RepopulateLMT(DateTime timeStamp, string secureHash)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "RepopulateLMT", new object[2] { timeStamp, secureHash });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedStatusCode> clientResult = new ClientResult<MicrofeedStatusCode>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<MicrofeedStatusCode> AddUserToPostPeopleList(string postIdentifier, string UserLoginName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "AddUserToPostPeopleList", new object[2] { postIdentifier, UserLoginName });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedStatusCode> clientResult = new ClientResult<MicrofeedStatusCode>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<MicrofeedStatusCode> DeleteUserFromPostPeopleList(string postIdentifier, string UserLoginName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "DeleteUserFromPostPeopleList", new object[2] { postIdentifier, UserLoginName });
		context.AddQuery(clientAction);
		ClientResult<MicrofeedStatusCode> clientResult = new ClientResult<MicrofeedStatusCode>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
