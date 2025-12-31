using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DirectoryInterface;

[ScriptType("SP.Directory.MyGroupsResult", ServerTypeId = "{3c4cbc76-e6b5-440d-a75d-7645ad2de67e}")]
public class MyGroupsResult : ClientObject
{
	[Remote]
	public IList<Dictionary<string, string>> GroupsList
	{
		get
		{
			CheckUninitializedProperty("GroupsList");
			return (IList<Dictionary<string, string>>)base.ObjectData.Properties["GroupsList"];
		}
	}

	[Remote]
	public bool HasNext
	{
		get
		{
			CheckUninitializedProperty("HasNext");
			return (bool)base.ObjectData.Properties["HasNext"];
		}
	}

	[Remote]
	public bool HasPrev
	{
		get
		{
			CheckUninitializedProperty("HasPrev");
			return (bool)base.ObjectData.Properties["HasPrev"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public MyGroupsResult(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "GroupsList":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["GroupsList"] = reader.ReadList<Dictionary<string, string>>();
			break;
		case "HasNext":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HasNext"] = reader.ReadBoolean();
			break;
		case "HasPrev":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HasPrev"] = reader.ReadBoolean();
			break;
		}
		return flag;
	}
}
