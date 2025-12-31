using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialRestActor", ServerTypeId = "{76f18988-e6d7-470c-9421-a221be0b951c}")]
public class SocialRestActor : ClientObject
{
	[Remote]
	public string FollowableItem
	{
		get
		{
			CheckUninitializedProperty("FollowableItem");
			return (string)base.ObjectData.Properties["FollowableItem"];
		}
	}

	[Remote]
	public SocialActor FollowableItemActor
	{
		get
		{
			CheckUninitializedProperty("FollowableItemActor");
			return (SocialActor)base.ObjectData.Properties["FollowableItemActor"];
		}
	}

	[Remote]
	public SocialActor Me
	{
		get
		{
			CheckUninitializedProperty("Me");
			return (SocialActor)base.ObjectData.Properties["Me"];
		}
	}

	public SocialRestActor(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{76f18988-e6d7-470c-9421-a221be0b951c}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SocialRestActor(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "FollowableItem":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FollowableItem"] = reader.ReadString();
			break;
		case "FollowableItemActor":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FollowableItemActor"] = reader.Read<SocialActor>();
			break;
		case "Me":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Me"] = reader.Read<SocialActor>();
			break;
		}
		return flag;
	}
}
