using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.RecycleBinItem", ServerTypeId = "{5ebf462e-9e9a-440c-992b-abbb3916563d}")]
public sealed class RecycleBinItem : ClientObject
{
	[Remote]
	public User Author
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Author", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "Author"));
				base.ObjectData.ClientObjectProperties["Author"] = user;
			}
			return user;
		}
	}

	[Remote]
	public User DeletedBy
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("DeletedBy", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "DeletedBy"));
				base.ObjectData.ClientObjectProperties["DeletedBy"] = user;
			}
			return user;
		}
	}

	[Remote]
	public DateTime DeletedDate
	{
		get
		{
			CheckUninitializedProperty("DeletedDate");
			return (DateTime)base.ObjectData.Properties["DeletedDate"];
		}
	}

	[Remote]
	public string DirName
	{
		get
		{
			CheckUninitializedProperty("DirName");
			return (string)base.ObjectData.Properties["DirName"];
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
	public RecycleBinItemState ItemState
	{
		get
		{
			CheckUninitializedProperty("ItemState");
			return (RecycleBinItemState)base.ObjectData.Properties["ItemState"];
		}
	}

	[Remote]
	public RecycleBinItemType ItemType
	{
		get
		{
			CheckUninitializedProperty("ItemType");
			return (RecycleBinItemType)base.ObjectData.Properties["ItemType"];
		}
	}

	[Remote]
	public string LeafName
	{
		get
		{
			CheckUninitializedProperty("LeafName");
			return (string)base.ObjectData.Properties["LeafName"];
		}
	}

	[Remote]
	public long Size
	{
		get
		{
			CheckUninitializedProperty("Size");
			return (long)base.ObjectData.Properties["Size"];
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
	public RecycleBinItem(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Author":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Author", Author, reader);
			Author.FromJson(reader);
			break;
		case "DeletedBy":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("DeletedBy", DeletedBy, reader);
			DeletedBy.FromJson(reader);
			break;
		case "DeletedDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DeletedDate"] = reader.ReadDateTime();
			break;
		case "DirName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DirName"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "ItemState":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ItemState"] = reader.ReadEnum<RecycleBinItemState>();
			break;
		case "ItemType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ItemType"] = reader.ReadEnum<RecycleBinItemType>();
			break;
		case "LeafName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LeafName"] = reader.ReadString();
			break;
		case "Size":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Size"] = reader.ReadInt64();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Title"] = reader.ReadString();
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

	[Remote]
	public void Restore()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Restore", null);
		context.AddQuery(query);
		RemoveFromParentCollection();
	}
}
