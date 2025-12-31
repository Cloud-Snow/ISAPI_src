using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.ChangedItem", ServerTypeId = "{78c8f4d6-fc4f-46d4-8d00-7bb050dd7059}")]
public class ChangedItem : ClientObject
{
	[Remote]
	public string ChangedBy
	{
		get
		{
			CheckUninitializedProperty("ChangedBy");
			return (string)base.ObjectData.Properties["ChangedBy"];
		}
	}

	[Remote]
	public DateTime ChangedTime
	{
		get
		{
			CheckUninitializedProperty("ChangedTime");
			return (DateTime)base.ObjectData.Properties["ChangedTime"];
		}
	}

	[Remote]
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public ChangedItemType ItemType
	{
		get
		{
			CheckUninitializedProperty("ItemType");
			return (ChangedItemType)base.ObjectData.Properties["ItemType"];
		}
	}

	[Remote]
	public ChangedOperationType Operation
	{
		get
		{
			CheckUninitializedProperty("Operation");
			return (ChangedOperationType)base.ObjectData.Properties["Operation"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ChangedItem(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ChangedBy":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ChangedBy"] = reader.ReadString();
			break;
		case "ChangedTime":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ChangedTime"] = reader.ReadDateTime();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "ItemType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ItemType"] = reader.ReadEnum<ChangedItemType>();
			break;
		case "Operation":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Operation"] = reader.ReadEnum<ChangedOperationType>();
			break;
		}
		return flag;
	}
}
