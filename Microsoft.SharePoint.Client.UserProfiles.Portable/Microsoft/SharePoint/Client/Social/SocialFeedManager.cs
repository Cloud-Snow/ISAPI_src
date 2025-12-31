using System.ComponentModel;
using System.IO;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialFeedManager", ServerTypeId = "{c32f5230-2ed0-48fa-ac80-e2ffa22e3d28}")]
public class SocialFeedManager : ClientObject
{
	[Remote]
	public SocialActor Owner
	{
		get
		{
			CheckUninitializedProperty("Owner");
			return (SocialActor)base.ObjectData.Properties["Owner"];
		}
	}

	[Remote]
	public string PersonalSitePortalUri
	{
		get
		{
			CheckUninitializedProperty("PersonalSitePortalUri");
			return (string)base.ObjectData.Properties["PersonalSitePortalUri"];
		}
	}

	public SocialFeedManager(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{c32f5230-2ed0-48fa-ac80-e2ffa22e3d28}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SocialFeedManager(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Owner":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Owner"] = reader.Read<SocialActor>();
			break;
		case "PersonalSitePortalUri":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PersonalSitePortalUri"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public ClientResult<SocialThread> CreatePost(string targetId, SocialPostCreationData creationData)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "CreatePost", new object[2] { targetId, creationData });
		context.AddQuery(clientAction);
		ClientResult<SocialThread> clientResult = new ClientResult<SocialThread>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<SocialAttachment> GetPreview(string itemUrl)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetPreview", new object[1] { itemUrl });
		context.AddQuery(clientAction);
		ClientResult<SocialAttachment> clientResult = new ClientResult<SocialAttachment>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<SocialThread> LikePost(string postId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "LikePost", new object[1] { postId });
		context.AddQuery(clientAction);
		ClientResult<SocialThread> clientResult = new ClientResult<SocialThread>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<SocialThread> UnlikePost(string postId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "UnlikePost", new object[1] { postId });
		context.AddQuery(clientAction);
		ClientResult<SocialThread> clientResult = new ClientResult<SocialThread>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<SocialThread> DeletePost(string postId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "DeletePost", new object[1] { postId });
		context.AddQuery(clientAction);
		ClientResult<SocialThread> clientResult = new ClientResult<SocialThread>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<SocialThread> LockThread(string threadId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "LockThread", new object[1] { threadId });
		context.AddQuery(clientAction);
		ClientResult<SocialThread> clientResult = new ClientResult<SocialThread>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<SocialThread> UnlockThread(string threadId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "UnlockThread", new object[1] { threadId });
		context.AddQuery(clientAction);
		ClientResult<SocialThread> clientResult = new ClientResult<SocialThread>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void SuppressThreadNotifications(string threadId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SuppressThreadNotifications", new object[1] { threadId });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<SocialFeed> GetFeed(SocialFeedType type, SocialFeedOptions options)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetFeed", new object[2] { type, options });
		context.AddQuery(clientAction);
		ClientResult<SocialFeed> clientResult = new ClientResult<SocialFeed>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<SocialFeed> GetFeedFor(string actorId, SocialFeedOptions options)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetFeedFor", new object[2] { actorId, options });
		context.AddQuery(clientAction);
		ClientResult<SocialFeed> clientResult = new ClientResult<SocialFeed>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<SocialFeed> GetMentions(bool clearUnreadMentions, SocialFeedOptions options)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetMentions", new object[2] { clearUnreadMentions, options });
		context.AddQuery(clientAction);
		ClientResult<SocialFeed> clientResult = new ClientResult<SocialFeed>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<int> GetUnreadMentionCount()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetUnreadMentionCount", null);
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<SocialThread> GetFullThread(string threadId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetFullThread", new object[1] { threadId });
		context.AddQuery(clientAction);
		ClientResult<SocialThread> clientResult = new ClientResult<SocialThread>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<SocialActor[]> GetAllLikers(string postId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetAllLikers", new object[1] { postId });
		context.AddQuery(clientAction);
		ClientResult<SocialActor[]> clientResult = new ClientResult<SocialActor[]>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<SocialAttachment> CreateImageAttachment(string name, string description, Stream imageData)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "CreateImageAttachment", new object[3] { name, description, imageData });
		context.AddQuery(clientAction);
		ClientResult<SocialAttachment> clientResult = new ClientResult<SocialAttachment>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<SocialAttachment> CreateFileAttachment(string name, string description, Stream fileData)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "CreateFileAttachment", new object[3] { name, description, fileData });
		context.AddQuery(clientAction);
		ClientResult<SocialAttachment> clientResult = new ClientResult<SocialAttachment>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<Stream> GetPreviewImage(string url, string key, string iv)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetPreviewImage", new object[3] { url, key, iv });
		context.AddQuery(clientAction);
		ClientResult<Stream> clientResult = new ClientResult<Stream>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
