using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DirectoryInterface;

[ScriptType("SP.Directory.Conversation", ServerTypeId = "{c418dd8c-96ee-41e2-871c-b6e2bcd74c3c}")]
public class Conversation : ClientObject
{
	[Remote]
	public bool IsRead
	{
		get
		{
			CheckUninitializedProperty("IsRead");
			return (bool)base.ObjectData.Properties["IsRead"];
		}
	}

	[Remote]
	public string Preview
	{
		get
		{
			CheckUninitializedProperty("Preview");
			return (string)base.ObjectData.Properties["Preview"];
		}
	}

	[Remote]
	public DateTime Sent
	{
		get
		{
			CheckUninitializedProperty("Sent");
			return (DateTime)base.ObjectData.Properties["Sent"];
		}
	}

	[Remote]
	public string Subject
	{
		get
		{
			CheckUninitializedProperty("Subject");
			return (string)base.ObjectData.Properties["Subject"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Conversation(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "IsRead":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsRead"] = reader.ReadBoolean();
			break;
		case "Preview":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Preview"] = reader.ReadString();
			break;
		case "Sent":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Sent"] = reader.ReadDateTime();
			break;
		case "Subject":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Subject"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
