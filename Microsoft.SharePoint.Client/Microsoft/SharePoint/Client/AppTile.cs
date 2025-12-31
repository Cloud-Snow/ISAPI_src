using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.AppTile", ServerTypeId = "{c84b5b09-0ab8-43f0-8a01-6a7a2ec4c7b9}")]
public class AppTile : ClientObject
{
	[Remote]
	public AppType AppType
	{
		get
		{
			CheckUninitializedProperty("AppType");
			return (AppType)base.ObjectData.Properties["AppType"];
		}
	}

	[Remote]
	public int ChildCount
	{
		get
		{
			CheckUninitializedProperty("ChildCount");
			return (int)base.ObjectData.Properties["ChildCount"];
		}
	}

	[Remote]
	public string LastModified
	{
		get
		{
			CheckUninitializedProperty("LastModified");
			return (string)base.ObjectData.Properties["LastModified"];
		}
	}

	[Remote]
	public string Target
	{
		get
		{
			CheckUninitializedProperty("Target");
			return (string)base.ObjectData.Properties["Target"];
		}
	}

	[Remote]
	public string Thumbnail
	{
		get
		{
			CheckUninitializedProperty("Thumbnail");
			return (string)base.ObjectData.Properties["Thumbnail"];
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
	public AppTile(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AppType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AppType"] = reader.ReadEnum<AppType>();
			break;
		case "ChildCount":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ChildCount"] = reader.ReadInt32();
			break;
		case "LastModified":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LastModified"] = reader.ReadString();
			break;
		case "Target":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Target"] = reader.ReadString();
			break;
		case "Thumbnail":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Thumbnail"] = reader.ReadString();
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
