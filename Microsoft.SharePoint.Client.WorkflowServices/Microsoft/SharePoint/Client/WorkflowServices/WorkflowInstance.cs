using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.WorkflowServices;

[ScriptType("SP.WorkflowServices.WorkflowInstance", ServerTypeId = "{aec0fe18-f5e5-4c65-a9d3-550b4169b1bc}")]
public class WorkflowInstance : ClientObject
{
	[Remote]
	public string FaultInfo
	{
		get
		{
			CheckUninitializedProperty("FaultInfo");
			return (string)base.ObjectData.Properties["FaultInfo"];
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
	public DateTime InstanceCreated
	{
		get
		{
			CheckUninitializedProperty("InstanceCreated");
			return (DateTime)base.ObjectData.Properties["InstanceCreated"];
		}
	}

	[Remote]
	public DateTime LastUpdated
	{
		get
		{
			CheckUninitializedProperty("LastUpdated");
			return (DateTime)base.ObjectData.Properties["LastUpdated"];
		}
	}

	[Remote]
	public IDictionary<string, string> Properties
	{
		get
		{
			CheckUninitializedProperty("Properties");
			return (IDictionary<string, string>)base.ObjectData.Properties["Properties"];
		}
	}

	[Remote]
	public WorkflowStatus Status
	{
		get
		{
			CheckUninitializedProperty("Status");
			return (WorkflowStatus)base.ObjectData.Properties["Status"];
		}
	}

	[Remote]
	public string UserStatus
	{
		get
		{
			CheckUninitializedProperty("UserStatus");
			return (string)base.ObjectData.Properties["UserStatus"];
		}
		set
		{
			base.ObjectData.Properties["UserStatus"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "UserStatus", value));
			}
		}
	}

	[Remote]
	public Guid WorkflowSubscriptionId
	{
		get
		{
			CheckUninitializedProperty("WorkflowSubscriptionId");
			return (Guid)base.ObjectData.Properties["WorkflowSubscriptionId"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public WorkflowInstance(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "FaultInfo":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FaultInfo"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "InstanceCreated":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["InstanceCreated"] = reader.ReadDateTime();
			break;
		case "LastUpdated":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LastUpdated"] = reader.ReadDateTime();
			break;
		case "Properties":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Properties"] = reader.ReadDictionary<string>();
			break;
		case "Status":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Status"] = reader.ReadEnum<WorkflowStatus>();
			break;
		case "UserStatus":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UserStatus"] = reader.ReadString();
			break;
		case "WorkflowSubscriptionId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WorkflowSubscriptionId"] = reader.ReadGuid();
			break;
		}
		return flag;
	}
}
