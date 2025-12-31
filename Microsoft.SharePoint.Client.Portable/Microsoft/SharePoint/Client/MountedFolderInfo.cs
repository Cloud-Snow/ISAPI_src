using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.MountedFolderInfo", ServerTypeId = "{5f2bbb09-0544-46d4-b398-33bd3962d5bf}")]
public sealed class MountedFolderInfo : ClientObject
{
	[Remote]
	public string FolderUrl
	{
		get
		{
			CheckUninitializedProperty("FolderUrl");
			return (string)base.ObjectData.Properties["FolderUrl"];
		}
	}

	[Remote]
	public bool HasEditPermission
	{
		get
		{
			CheckUninitializedProperty("HasEditPermission");
			return (bool)base.ObjectData.Properties["HasEditPermission"];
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
	public ListTemplateType ListTemplateType
	{
		get
		{
			CheckUninitializedProperty("ListTemplateType");
			return (ListTemplateType)base.ObjectData.Properties["ListTemplateType"];
		}
	}

	[Remote]
	public string ListViewUrl
	{
		get
		{
			CheckUninitializedProperty("ListViewUrl");
			return (string)base.ObjectData.Properties["ListViewUrl"];
		}
	}

	[Remote]
	public string WebUrl
	{
		get
		{
			CheckUninitializedProperty("WebUrl");
			return (string)base.ObjectData.Properties["WebUrl"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public MountedFolderInfo(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "FolderUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FolderUrl"] = reader.ReadString();
			break;
		case "HasEditPermission":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HasEditPermission"] = reader.ReadBoolean();
			break;
		case "ItemId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ItemId"] = reader.ReadInt32();
			break;
		case "ListTemplateType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ListTemplateType"] = reader.ReadEnum<ListTemplateType>();
			break;
		case "ListViewUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ListViewUrl"] = reader.ReadString();
			break;
		case "WebUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WebUrl"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
