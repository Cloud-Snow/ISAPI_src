using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialRestFollowingManager", ServerTypeId = "{2892e6d4-16da-47bf-a33f-a3c8942503cf}")]
public class SocialRestFollowingManager : ClientObject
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

	[Remote]
	public string MyFollowedDocumentsUri
	{
		get
		{
			CheckUninitializedProperty("MyFollowedDocumentsUri");
			return (string)base.ObjectData.Properties["MyFollowedDocumentsUri"];
		}
	}

	[Remote]
	public string MyFollowedSitesUri
	{
		get
		{
			CheckUninitializedProperty("MyFollowedSitesUri");
			return (string)base.ObjectData.Properties["MyFollowedSitesUri"];
		}
	}

	[Remote]
	public SocialActor SocialActor
	{
		get
		{
			CheckUninitializedProperty("SocialActor");
			return (SocialActor)base.ObjectData.Properties["SocialActor"];
		}
	}

	public SocialRestFollowingManager(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{2892e6d4-16da-47bf-a33f-a3c8942503cf}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SocialRestFollowingManager(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "MyFollowedDocumentsUri":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MyFollowedDocumentsUri"] = reader.ReadString();
			break;
		case "MyFollowedSitesUri":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MyFollowedSitesUri"] = reader.ReadString();
			break;
		case "SocialActor":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SocialActor"] = reader.Read<SocialActor>();
			break;
		}
		return flag;
	}
}
