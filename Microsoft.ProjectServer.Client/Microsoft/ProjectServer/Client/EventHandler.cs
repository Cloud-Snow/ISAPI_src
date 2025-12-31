using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.EventHandler", ServerTypeId = "{9aa291cc-596f-4b0c-b54a-3965d261835f}")]
public class EventHandler : ClientObject
{
	[Remote]
	public string AssemblyName
	{
		get
		{
			CheckUninitializedProperty("AssemblyName");
			return (string)base.ObjectData.Properties["AssemblyName"];
		}
		set
		{
			base.ObjectData.Properties["AssemblyName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AssemblyName", value));
			}
		}
	}

	[Remote]
	public string ClassName
	{
		get
		{
			CheckUninitializedProperty("ClassName");
			return (string)base.ObjectData.Properties["ClassName"];
		}
		set
		{
			base.ObjectData.Properties["ClassName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ClassName", value));
			}
		}
	}

	[Remote]
	public string Description
	{
		get
		{
			CheckUninitializedProperty("Description");
			return (string)base.ObjectData.Properties["Description"];
		}
		set
		{
			base.ObjectData.Properties["Description"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Description", value));
			}
		}
	}

	[Remote]
	public string EndpointUrl
	{
		get
		{
			CheckUninitializedProperty("EndpointUrl");
			return (string)base.ObjectData.Properties["EndpointUrl"];
		}
		set
		{
			base.ObjectData.Properties["EndpointUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EndpointUrl", value));
			}
		}
	}

	[Remote]
	public Event Event
	{
		get
		{
			Event obj;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Event", out var value))
			{
				obj = (Event)value;
			}
			else
			{
				obj = new Event(base.Context, new ObjectPathProperty(base.Context, base.Path, "Event"));
				base.ObjectData.ClientObjectProperties["Event"] = obj;
			}
			return obj;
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
	public string Name
	{
		get
		{
			CheckUninitializedProperty("Name");
			return (string)base.ObjectData.Properties["Name"];
		}
		set
		{
			base.ObjectData.Properties["Name"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Name", value));
			}
		}
	}

	[Remote]
	public int Order
	{
		get
		{
			CheckUninitializedProperty("Order");
			return (int)base.ObjectData.Properties["Order"];
		}
		set
		{
			base.ObjectData.Properties["Order"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Order", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public EventHandler(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AssemblyName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AssemblyName"] = reader.ReadString();
			break;
		case "ClassName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ClassName"] = reader.ReadString();
			break;
		case "Description":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Description"] = reader.ReadString();
			break;
		case "EndpointUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EndpointUrl"] = reader.ReadString();
			break;
		case "Event":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Event", Event, reader);
			Event.FromJson(reader);
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "Order":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Order"] = reader.ReadInt32();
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
}
