using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.BusinessData.MetadataModel;

[ScriptType("SP.BusinessData.LobSystemInstance", ServerTypeId = "{a59e617a-fed3-4c3f-8b2c-bb11edbf7827}")]
public sealed class LobSystemInstance : ClientObject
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
	public LobSystemInstance(ClientRuntimeContext context, ObjectPath objectPath)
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
}
