using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.ChangeItem", ServerTypeId = "{3e4716ac-a622-4d48-bc14-3fecabd52e21}")]
public sealed class ChangeItem : Change
{
	[Remote]
	public string Editor
	{
		get
		{
			CheckUninitializedProperty("Editor");
			return (string)base.ObjectData.Properties["Editor"];
		}
	}

	[Remote]
	public int ItemId
	{
		get
		{
			CheckUninitializedProperty("ItemId");
			return (int)base.ObjectData.Properties["ItemId"];
		}
	}

	[Remote]
	public Guid ListId
	{
		get
		{
			CheckUninitializedProperty("ListId");
			return (Guid)base.ObjectData.Properties["ListId"];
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

	[Remote]
	public Guid WebId
	{
		get
		{
			CheckUninitializedProperty("WebId");
			return (Guid)base.ObjectData.Properties["WebId"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ChangeItem(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Editor":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Editor"] = reader.ReadString();
			break;
		case "ItemId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ItemId"] = reader.ReadInt32();
			break;
		case "ListId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ListId"] = reader.ReadGuid();
			break;
		case "ServerRelativeUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ServerRelativeUrl"] = reader.ReadString();
			break;
		case "WebId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WebId"] = reader.ReadGuid();
			break;
		}
		return flag;
	}
}
