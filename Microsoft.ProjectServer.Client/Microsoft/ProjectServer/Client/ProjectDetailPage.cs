using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.ProjectDetailPage", ServerTypeId = "{a2338252-12de-4260-8c4e-82393bf11fa0}")]
public class ProjectDetailPage : ClientObject
{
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
	public ListItem Item
	{
		get
		{
			ListItem listItem;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Item", out var value))
			{
				listItem = (ListItem)value;
			}
			else
			{
				listItem = new ListItem(base.Context, new ObjectPathProperty(base.Context, base.Path, "Item"));
				base.ObjectData.ClientObjectProperties["Item"] = listItem;
			}
			return listItem;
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
	public ProjectDetailPageType PageType
	{
		get
		{
			CheckUninitializedProperty("PageType");
			return (ProjectDetailPageType)base.ObjectData.Properties["PageType"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ProjectDetailPage(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "Item":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Item", Item, reader);
			Item.FromJson(reader);
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "PageType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PageType"] = reader.ReadEnum<ProjectDetailPageType>();
			break;
		}
		return flag;
	}
}
