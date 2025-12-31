using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.MountPointInfo", ServerTypeId = "{30bc42fc-5aeb-4221-9bf1-6181619b9aa0}")]
public sealed class MountPointInfo : ClientObject
{
	[Remote]
	public string Name
	{
		get
		{
			CheckUninitializedProperty("Name");
			return (string)base.ObjectData.Properties["Name"];
		}
	}

	[Remote]
	public string RedirectUrl
	{
		get
		{
			CheckUninitializedProperty("RedirectUrl");
			return (string)base.ObjectData.Properties["RedirectUrl"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public MountPointInfo(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "RedirectUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RedirectUrl"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
