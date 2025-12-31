using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.Task", ServerTypeId = "{af0507b6-ef4f-4029-a48a-943afe14aea6}")]
public sealed class Task : ClientObject
{
	[Remote]
	public string[] CustomAttributes
	{
		get
		{
			CheckUninitializedProperty("CustomAttributes");
			return (string[])base.ObjectData.Properties["CustomAttributes"];
		}
		set
		{
			base.ObjectData.Properties["CustomAttributes"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CustomAttributes", value));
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
	public DateTime DueDate
	{
		get
		{
			CheckUninitializedProperty("DueDate");
			return (DateTime)base.ObjectData.Properties["DueDate"];
		}
		set
		{
			base.ObjectData.Properties["DueDate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DueDate", value));
			}
		}
	}

	[Remote]
	public string EditUrl
	{
		get
		{
			CheckUninitializedProperty("EditUrl");
			return (string)base.ObjectData.Properties["EditUrl"];
		}
		set
		{
			base.ObjectData.Properties["EditUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EditUrl", value));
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
	public bool IsCompleted
	{
		get
		{
			CheckUninitializedProperty("IsCompleted");
			return (bool)base.ObjectData.Properties["IsCompleted"];
		}
		set
		{
			base.ObjectData.Properties["IsCompleted"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsCompleted", value));
			}
		}
	}

	[Remote]
	public bool IsPersonal
	{
		get
		{
			CheckUninitializedProperty("IsPersonal");
			return (bool)base.ObjectData.Properties["IsPersonal"];
		}
		set
		{
			base.ObjectData.Properties["IsPersonal"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsPersonal", value));
			}
		}
	}

	[Remote]
	public bool IsReadOnly
	{
		get
		{
			CheckUninitializedProperty("IsReadOnly");
			return (bool)base.ObjectData.Properties["IsReadOnly"];
		}
		set
		{
			base.ObjectData.Properties["IsReadOnly"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsReadOnly", value));
			}
		}
	}

	[Remote]
	public DateTime LastModified
	{
		get
		{
			CheckUninitializedProperty("LastModified");
			return (DateTime)base.ObjectData.Properties["LastModified"];
		}
		set
		{
			base.ObjectData.Properties["LastModified"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LastModified", value));
			}
		}
	}

	[Remote]
	public int LocationId
	{
		get
		{
			CheckUninitializedProperty("LocationId");
			return (int)base.ObjectData.Properties["LocationId"];
		}
		set
		{
			base.ObjectData.Properties["LocationId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LocationId", value));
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
	public PinAge PinAge
	{
		get
		{
			CheckUninitializedProperty("PinAge");
			return (PinAge)base.ObjectData.Properties["PinAge"];
		}
		set
		{
			base.ObjectData.Properties["PinAge"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "PinAge", value));
			}
		}
	}

	[Remote]
	public string SerializedCustomDataForClient
	{
		get
		{
			CheckUninitializedProperty("SerializedCustomDataForClient");
			return (string)base.ObjectData.Properties["SerializedCustomDataForClient"];
		}
		set
		{
			base.ObjectData.Properties["SerializedCustomDataForClient"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SerializedCustomDataForClient", value));
			}
		}
	}

	[Remote]
	public DateTime StartDate
	{
		get
		{
			CheckUninitializedProperty("StartDate");
			return (DateTime)base.ObjectData.Properties["StartDate"];
		}
		set
		{
			base.ObjectData.Properties["StartDate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "StartDate", value));
			}
		}
	}

	public Task(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{af0507b6-ef4f-4029-a48a-943afe14aea6}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Task(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "CustomAttributes":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CustomAttributes"] = reader.ReadStringArray();
			break;
		case "Description":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Description"] = reader.ReadString();
			break;
		case "DueDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DueDate"] = reader.ReadDateTime();
			break;
		case "EditUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EditUrl"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadInt32();
			break;
		case "IsCompleted":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsCompleted"] = reader.ReadBoolean();
			break;
		case "IsPersonal":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsPersonal"] = reader.ReadBoolean();
			break;
		case "IsReadOnly":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsReadOnly"] = reader.ReadBoolean();
			break;
		case "LastModified":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LastModified"] = reader.ReadDateTime();
			break;
		case "LocationId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LocationId"] = reader.ReadInt32();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "PinAge":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PinAge"] = reader.ReadEnum<PinAge>();
			break;
		case "SerializedCustomDataForClient":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SerializedCustomDataForClient"] = reader.ReadString();
			break;
		case "StartDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StartDate"] = reader.ReadDateTime();
			break;
		}
		return flag;
	}
}
