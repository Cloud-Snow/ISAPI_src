using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedData", ServerTypeId = "{9b70d32c-7b10-490a-8a54-9f4e17b34288}")]
public class MicrofeedData : ClientObject
{
	[Remote]
	public DateTime Created
	{
		get
		{
			CheckUninitializedProperty("Created");
			return (DateTime)base.ObjectData.Properties["Created"];
		}
		set
		{
			base.ObjectData.Properties["Created"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Created", value));
			}
		}
	}

	[Remote]
	public IDictionary<string, object> Data
	{
		get
		{
			CheckUninitializedProperty("Data");
			return (IDictionary<string, object>)base.ObjectData.Properties["Data"];
		}
		set
		{
			base.ObjectData.Properties["Data"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Data", value));
			}
		}
	}

	[Remote]
	public int DefinitionId
	{
		get
		{
			CheckUninitializedProperty("DefinitionId");
			return (int)base.ObjectData.Properties["DefinitionId"];
		}
		set
		{
			base.ObjectData.Properties["DefinitionId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefinitionId", value));
			}
		}
	}

	[Remote]
	public MicroBlogType ItemType
	{
		get
		{
			CheckUninitializedProperty("ItemType");
			return (MicroBlogType)base.ObjectData.Properties["ItemType"];
		}
		set
		{
			base.ObjectData.Properties["ItemType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ItemType", value));
			}
		}
	}

	[Remote]
	public DateTime Modified
	{
		get
		{
			CheckUninitializedProperty("Modified");
			return (DateTime)base.ObjectData.Properties["Modified"];
		}
		set
		{
			base.ObjectData.Properties["Modified"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Modified", value));
			}
		}
	}

	[Remote]
	public string TargetIdentifier
	{
		get
		{
			CheckUninitializedProperty("TargetIdentifier");
			return (string)base.ObjectData.Properties["TargetIdentifier"];
		}
		set
		{
			base.ObjectData.Properties["TargetIdentifier"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TargetIdentifier", value));
			}
		}
	}

	[Remote]
	public string Version
	{
		get
		{
			CheckUninitializedProperty("Version");
			return (string)base.ObjectData.Properties["Version"];
		}
		set
		{
			base.ObjectData.Properties["Version"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Version", value));
			}
		}
	}

	public MicrofeedData(ClientRuntimeContext context, MicrofeedStore store, IDictionary<string, object> props)
		: this(context, new ObjectPathConstructor(context, "{9b70d32c-7b10-490a-8a54-9f4e17b34288}", new object[2] { store, props }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public MicrofeedData(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Created":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Created"] = reader.ReadDateTime();
			break;
		case "Data":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Data"] = reader.ReadDictionary<object>();
			break;
		case "DefinitionId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefinitionId"] = reader.ReadInt32();
			break;
		case "ItemType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ItemType"] = reader.ReadEnum<MicroBlogType>();
			break;
		case "Modified":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Modified"] = reader.ReadDateTime();
			break;
		case "TargetIdentifier":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TargetIdentifier"] = reader.ReadString();
			break;
		case "Version":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Version"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public void AddAttachment(string name, byte[] bytes)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "AddAttachment", new object[2] { name, bytes });
		context.AddQuery(query);
	}

	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}

	[Remote]
	public void SystemUpdate()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SystemUpdate", null);
		context.AddQuery(query);
	}
}
