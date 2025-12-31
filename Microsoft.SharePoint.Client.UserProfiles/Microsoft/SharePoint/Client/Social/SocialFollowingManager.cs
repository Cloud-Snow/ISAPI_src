using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialFollowingManager", ServerTypeId = "{651f2511-b4a4-4c3d-8c12-b049c7f79d69}")]
public class SocialFollowingManager : ClientObject
{
	[Remote]
	public string FollowedDocumentsUri
	{
		get
		{
			CheckUninitializedProperty("FollowedDocumentsUri");
			return (string)base.ObjectData.Properties["FollowedDocumentsUri"];
		}
	}

	[Remote]
	public string FollowedSitesUri
	{
		get
		{
			CheckUninitializedProperty("FollowedSitesUri");
			return (string)base.ObjectData.Properties["FollowedSitesUri"];
		}
	}

	public SocialFollowingManager(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{651f2511-b4a4-4c3d-8c12-b049c7f79d69}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SocialFollowingManager(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "FollowedDocumentsUri":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FollowedDocumentsUri"] = reader.ReadString();
			break;
		case "FollowedSitesUri":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FollowedSitesUri"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public ClientResult<SocialFollowResult> Follow(SocialActorInfo actor)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Follow", new object[1] { actor });
		context.AddQuery(clientAction);
		ClientResult<SocialFollowResult> clientResult = new ClientResult<SocialFollowResult>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<bool> StopFollowing(SocialActorInfo actor)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "StopFollowing", new object[1] { actor });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<bool> IsFollowed(SocialActorInfo actor)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "IsFollowed", new object[1] { actor });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<SocialActor[]> GetFollowed(SocialActorTypes types)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetFollowed", new object[1] { types });
		context.AddQuery(clientAction);
		ClientResult<SocialActor[]> clientResult = new ClientResult<SocialActor[]>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<int> GetFollowedCount(SocialActorTypes types)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetFollowedCount", new object[1] { types });
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<SocialActor[]> GetFollowers()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetFollowers", null);
		context.AddQuery(clientAction);
		ClientResult<SocialActor[]> clientResult = new ClientResult<SocialActor[]>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<SocialActor[]> GetSuggestions()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetSuggestions", null);
		context.AddQuery(clientAction);
		ClientResult<SocialActor[]> clientResult = new ClientResult<SocialActor[]>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
