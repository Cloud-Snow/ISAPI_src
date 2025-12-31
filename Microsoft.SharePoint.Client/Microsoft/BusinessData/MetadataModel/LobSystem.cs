using System.ComponentModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Client;

namespace Microsoft.BusinessData.MetadataModel;

[ScriptType("SP.BusinessData.LobSystem", ServerTypeId = "{84eff1c0-d351-441f-a57f-f73a0785ccec}")]
public sealed class LobSystem : ClientObject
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

	[EditorBrowsable(EditorBrowsableState.Never)]
	public LobSystem(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "Name")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
		}
		return flag;
	}

	[Remote]
	public LobSystemInstanceCollection GetLobSystemInstances()
	{
		ClientRuntimeContext context = base.Context;
		return new LobSystemInstanceCollection(context, new ObjectPathMethod(context, base.Path, "GetLobSystemInstances", null));
	}
}
