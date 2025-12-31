using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.BusinessData.MetadataModel;

[ScriptType("SP.BusinessData.Filter", ServerTypeId = "{ea36af83-3d6a-4ae3-9eb1-4ed8e85eb176}")]
public sealed class Filter : ClientObject
{
	[Remote]
	public string DefaultDisplayName
	{
		get
		{
			CheckUninitializedProperty("DefaultDisplayName");
			return (string)base.ObjectData.Properties["DefaultDisplayName"];
		}
	}

	[Remote]
	public string FilterField
	{
		get
		{
			CheckUninitializedProperty("FilterField");
			return (string)base.ObjectData.Properties["FilterField"];
		}
	}

	[Remote]
	public string FilterType
	{
		get
		{
			CheckUninitializedProperty("FilterType");
			return (string)base.ObjectData.Properties["FilterType"];
		}
	}

	[Remote]
	public string LocalizedDisplayName
	{
		get
		{
			CheckUninitializedProperty("LocalizedDisplayName");
			return (string)base.ObjectData.Properties["LocalizedDisplayName"];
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
	public int ValueCount
	{
		get
		{
			CheckUninitializedProperty("ValueCount");
			return (int)base.ObjectData.Properties["ValueCount"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Filter(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "DefaultDisplayName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultDisplayName"] = reader.ReadString();
			break;
		case "FilterField":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FilterField"] = reader.ReadString();
			break;
		case "FilterType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FilterType"] = reader.ReadString();
			break;
		case "LocalizedDisplayName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LocalizedDisplayName"] = reader.ReadString();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "ValueCount":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ValueCount"] = reader.ReadInt32();
			break;
		}
		return flag;
	}
}
