using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.WorkflowServices;

[ScriptType("SP.WorkflowServices.WorkflowSubscription", ServerTypeId = "{d185ede6-c3c3-4d37-9e8c-2382deb37708}")]
public class WorkflowSubscription : ClientObject
{
	[Remote]
	public Guid DefinitionId
	{
		get
		{
			CheckUninitializedProperty("DefinitionId");
			return (Guid)base.ObjectData.Properties["DefinitionId"];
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
	public bool Enabled
	{
		get
		{
			CheckUninitializedProperty("Enabled");
			return (bool)base.ObjectData.Properties["Enabled"];
		}
		set
		{
			base.ObjectData.Properties["Enabled"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Enabled", value));
			}
		}
	}

	[Remote]
	public Guid EventSourceId
	{
		get
		{
			CheckUninitializedProperty("EventSourceId");
			return (Guid)base.ObjectData.Properties["EventSourceId"];
		}
		set
		{
			base.ObjectData.Properties["EventSourceId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EventSourceId", value));
			}
		}
	}

	[Remote]
	public IList<string> EventTypes
	{
		get
		{
			CheckUninitializedProperty("EventTypes");
			return (IList<string>)base.ObjectData.Properties["EventTypes"];
		}
		set
		{
			base.ObjectData.Properties["EventTypes"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EventTypes", value));
			}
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
	public bool ManualStartBypassesActivationLimit
	{
		get
		{
			CheckUninitializedProperty("ManualStartBypassesActivationLimit");
			return (bool)base.ObjectData.Properties["ManualStartBypassesActivationLimit"];
		}
		set
		{
			base.ObjectData.Properties["ManualStartBypassesActivationLimit"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ManualStartBypassesActivationLimit", value));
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
	public string ParentContentTypeId
	{
		get
		{
			CheckUninitializedProperty("ParentContentTypeId");
			return (string)base.ObjectData.Properties["ParentContentTypeId"];
		}
		set
		{
			base.ObjectData.Properties["ParentContentTypeId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ParentContentTypeId", value));
			}
		}
	}

	[Remote]
	public IDictionary<string, string> PropertyDefinitions
	{
		get
		{
			CheckUninitializedProperty("PropertyDefinitions");
			return (IDictionary<string, string>)base.ObjectData.Properties["PropertyDefinitions"];
		}
	}

	[Remote]
	public string StatusFieldName
	{
		get
		{
			CheckUninitializedProperty("StatusFieldName");
			return (string)base.ObjectData.Properties["StatusFieldName"];
		}
		set
		{
			base.ObjectData.Properties["StatusFieldName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "StatusFieldName", value));
			}
		}
	}

	public WorkflowSubscription(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{d185ede6-c3c3-4d37-9e8c-2382deb37708}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public WorkflowSubscription(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "DefinitionId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefinitionId"] = reader.ReadGuid();
			break;
		case "Enabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Enabled"] = reader.ReadBoolean();
			break;
		case "EventSourceId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EventSourceId"] = reader.ReadGuid();
			break;
		case "EventTypes":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EventTypes"] = reader.ReadList<string>();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "ManualStartBypassesActivationLimit":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ManualStartBypassesActivationLimit"] = reader.ReadBoolean();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "ParentContentTypeId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ParentContentTypeId"] = reader.ReadString();
			break;
		case "PropertyDefinitions":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PropertyDefinitions"] = reader.ReadDictionary<string>();
			break;
		case "StatusFieldName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StatusFieldName"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public void SetProperty(string name, string value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetProperty", new object[2] { name, value });
		context.AddQuery(query);
	}

	[Remote]
	public void SetExternalVariable(string name, string value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetExternalVariable", new object[2] { name, value });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<string> GetExternalVariable(string name)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetExternalVariable", new object[1] { name });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
