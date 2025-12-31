using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.Location", ServerTypeId = "{0280ffca-96c5-4c96-bbbb-759887950afd}")]
public sealed class Location : ClientObject
{
	[Remote]
	public string Color
	{
		get
		{
			CheckUninitializedProperty("Color");
			return (string)base.ObjectData.Properties["Color"];
		}
		set
		{
			base.ObjectData.Properties["Color"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Color", value));
			}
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
		set
		{
			base.ObjectData.Properties["Id"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Id", value));
			}
		}
	}

	[Remote]
	public bool Important
	{
		get
		{
			CheckUninitializedProperty("Important");
			return (bool)base.ObjectData.Properties["Important"];
		}
		set
		{
			base.ObjectData.Properties["Important"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Important", value));
			}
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
	public int ParentId
	{
		get
		{
			CheckUninitializedProperty("ParentId");
			return (int)base.ObjectData.Properties["ParentId"];
		}
		set
		{
			base.ObjectData.Properties["ParentId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ParentId", value));
			}
		}
	}

	[Remote]
	public string RootProviderKey
	{
		get
		{
			CheckUninitializedProperty("RootProviderKey");
			return (string)base.ObjectData.Properties["RootProviderKey"];
		}
		set
		{
			base.ObjectData.Properties["RootProviderKey"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RootProviderKey", value));
			}
		}
	}

	[Remote]
	public string Url
	{
		get
		{
			CheckUninitializedProperty("Url");
			return (string)base.ObjectData.Properties["Url"];
		}
		set
		{
			base.ObjectData.Properties["Url"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Url", value));
			}
		}
	}

	public Location(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{0280ffca-96c5-4c96-bbbb-759887950afd}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Location(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Color":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Color"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadInt32();
			break;
		case "Important":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Important"] = reader.ReadBoolean();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "ParentId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ParentId"] = reader.ReadInt32();
			break;
		case "RootProviderKey":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RootProviderKey"] = reader.ReadString();
			break;
		case "Url":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Url"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
