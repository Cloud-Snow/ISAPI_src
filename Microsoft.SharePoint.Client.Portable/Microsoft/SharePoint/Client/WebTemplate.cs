using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.WebTemplate", ServerTypeId = "{2be10268-4be1-4b5a-850d-d06b137a9c40}")]
public class WebTemplate : ClientObject
{
	[Remote]
	public string Description
	{
		get
		{
			CheckUninitializedProperty("Description");
			return (string)base.ObjectData.Properties["Description"];
		}
	}

	[Remote]
	public string DisplayCategory
	{
		get
		{
			CheckUninitializedProperty("DisplayCategory");
			return (string)base.ObjectData.Properties["DisplayCategory"];
		}
	}

	[Remote]
	public int Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (int)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public string ImageUrl
	{
		get
		{
			CheckUninitializedProperty("ImageUrl");
			return (string)base.ObjectData.Properties["ImageUrl"];
		}
	}

	[Remote]
	public bool IsHidden
	{
		get
		{
			CheckUninitializedProperty("IsHidden");
			return (bool)base.ObjectData.Properties["IsHidden"];
		}
	}

	[Remote]
	public bool IsRootWebOnly
	{
		get
		{
			CheckUninitializedProperty("IsRootWebOnly");
			return (bool)base.ObjectData.Properties["IsRootWebOnly"];
		}
	}

	[Remote]
	public bool IsSubWebOnly
	{
		get
		{
			CheckUninitializedProperty("IsSubWebOnly");
			return (bool)base.ObjectData.Properties["IsSubWebOnly"];
		}
	}

	[Remote]
	public uint Lcid
	{
		get
		{
			CheckUninitializedProperty("Lcid");
			return (uint)base.ObjectData.Properties["Lcid"];
		}
	}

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
	public string Title
	{
		get
		{
			CheckUninitializedProperty("Title");
			return (string)base.ObjectData.Properties["Title"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public WebTemplate(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Description":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Description"] = reader.ReadString();
			break;
		case "DisplayCategory":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DisplayCategory"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadInt32();
			break;
		case "ImageUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ImageUrl"] = reader.ReadString();
			break;
		case "IsHidden":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsHidden"] = reader.ReadBoolean();
			break;
		case "IsRootWebOnly":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsRootWebOnly"] = reader.ReadBoolean();
			break;
		case "IsSubWebOnly":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsSubWebOnly"] = reader.ReadBoolean();
			break;
		case "Lcid":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Lcid"] = reader.ReadUInt32();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Title"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
