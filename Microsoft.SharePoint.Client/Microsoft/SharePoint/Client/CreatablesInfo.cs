using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.CreatablesInfo", ServerTypeId = "{9ec9b742-583b-4a15-b1e8-23c8e0d7b6df}")]
public sealed class CreatablesInfo : ClientObject
{
	[Remote]
	public bool CanCreateFolders
	{
		get
		{
			CheckUninitializedProperty("CanCreateFolders");
			return (bool)base.ObjectData.Properties["CanCreateFolders"];
		}
	}

	[Remote]
	public bool CanCreateItems
	{
		get
		{
			CheckUninitializedProperty("CanCreateItems");
			return (bool)base.ObjectData.Properties["CanCreateItems"];
		}
	}

	[Remote]
	public bool CanUploadFiles
	{
		get
		{
			CheckUninitializedProperty("CanUploadFiles");
			return (bool)base.ObjectData.Properties["CanUploadFiles"];
		}
	}

	[Remote]
	public CreatableItemInfoCollection CreatablesCollection
	{
		get
		{
			CheckUninitializedProperty("CreatablesCollection");
			return (CreatableItemInfoCollection)base.ObjectData.Properties["CreatablesCollection"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public CreatablesInfo(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "CanCreateFolders":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanCreateFolders"] = reader.ReadBoolean();
			break;
		case "CanCreateItems":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanCreateItems"] = reader.ReadBoolean();
			break;
		case "CanUploadFiles":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanUploadFiles"] = reader.ReadBoolean();
			break;
		case "CreatablesCollection":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CreatablesCollection"] = reader.Read<CreatableItemInfoCollection>();
			break;
		}
		return flag;
	}
}
