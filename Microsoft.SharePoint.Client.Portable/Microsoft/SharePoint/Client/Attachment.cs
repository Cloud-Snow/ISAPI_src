using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.Attachment", ServerTypeId = "{abd102de-1731-4be2-ae7e-3515371cc5c7}")]
public sealed class Attachment : ClientObject
{
	[Remote]
	public string FileName
	{
		get
		{
			CheckUninitializedProperty("FileName");
			return (string)base.ObjectData.Properties["FileName"];
		}
	}

	[Remote]
	public string ServerRelativeUrl
	{
		get
		{
			CheckUninitializedProperty("ServerRelativeUrl");
			return (string)base.ObjectData.Properties["ServerRelativeUrl"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Attachment(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "FileName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FileName"] = reader.ReadString();
			break;
		case "ServerRelativeUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ServerRelativeUrl"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public void DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteObject", null);
		context.AddQuery(query);
		RemoveFromParentCollection();
	}
}
