using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialRestThread", ServerTypeId = "{10237333-95ce-447d-80f0-2025548f7da5}")]
public class SocialRestThread : ClientObject
{
	[Remote]
	public string ID
	{
		get
		{
			CheckUninitializedProperty("ID");
			return (string)base.ObjectData.Properties["ID"];
		}
	}

	[Remote]
	public SocialThread SocialThread
	{
		get
		{
			CheckUninitializedProperty("SocialThread");
			return (SocialThread)base.ObjectData.Properties["SocialThread"];
		}
	}

	public SocialRestThread(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{10237333-95ce-447d-80f0-2025548f7da5}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SocialRestThread(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ID":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ID"] = reader.ReadString();
			break;
		case "SocialThread":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SocialThread"] = reader.Read<SocialThread>();
			break;
		}
		return flag;
	}
}
