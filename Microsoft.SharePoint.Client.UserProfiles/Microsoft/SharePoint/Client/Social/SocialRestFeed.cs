using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialRestFeed", ServerTypeId = "{81c08601-c142-4364-b182-7a0b1052d341}")]
public class SocialRestFeed : ClientObject
{
	[Remote]
	public SocialFeed SocialFeed
	{
		get
		{
			CheckUninitializedProperty("SocialFeed");
			return (SocialFeed)base.ObjectData.Properties["SocialFeed"];
		}
	}

	public SocialRestFeed(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{81c08601-c142-4364-b182-7a0b1052d341}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SocialRestFeed(ClientRuntimeContext context, ObjectPath objectPath)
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
		string text;
		if ((text = peekedName) != null && text == "SocialFeed")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SocialFeed"] = reader.Read<SocialFeed>();
		}
		return flag;
	}
}
