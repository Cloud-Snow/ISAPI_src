using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.StatusAssignment", ServerTypeId = "{756f4346-380d-4951-aed0-a3ebfe083888}")]
public class StatusAssignment : ClientObject
{
	public Dictionary<string, object> FieldValues
	{
		get
		{
			Dictionary<string, object> dictionary = null;
			object value = null;
			if (base.ObjectData.MethodReturnObjects.TryGetValue("$m_dict", out value))
			{
				dictionary = value as Dictionary<string, object>;
			}
			if (dictionary == null)
			{
				dictionary = new Dictionary<string, object>();
				base.ObjectData.MethodReturnObjects["$m_dict"] = dictionary;
			}
			return dictionary;
		}
	}

	public object this[string fieldName]
	{
		[PseudoRemote(Name = "GetFieldValue")]
		get
		{
			return GetFieldValue(fieldName);
		}
		[Remote(Name = "SetCustomFieldValue")]
		set
		{
			SetCustomFieldValue(fieldName, value);
		}
	}

	[Remote]
	public DateTime ActualFinish
	{
		get
		{
			CheckUninitializedProperty("ActualFinish");
			return (DateTime)base.ObjectData.Properties["ActualFinish"];
		}
		set
		{
			base.ObjectData.Properties["ActualFinish"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ActualFinish", value));
			}
		}
	}

	[Remote]
	public string ActualOvertime
	{
		get
		{
			CheckUninitializedProperty("ActualOvertime");
			return (string)base.ObjectData.Properties["ActualOvertime"];
		}
		set
		{
			base.ObjectData.Properties["ActualOvertime"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ActualOvertime", value));
			}
		}
	}

	[Remote]
	public TimeSpan ActualOvertimeTimeSpan
	{
		get
		{
			CheckUninitializedProperty("ActualOvertimeTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["ActualOvertimeTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["ActualOvertimeTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ActualOvertimeTimeSpan", value));
			}
		}
	}

	[Remote]
	public DateTime ActualStart
	{
		get
		{
			CheckUninitializedProperty("ActualStart");
			return (DateTime)base.ObjectData.Properties["ActualStart"];
		}
		set
		{
			base.ObjectData.Properties["ActualStart"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ActualStart", value));
			}
		}
	}

	[Remote]
	public string ActualWork
	{
		get
		{
			CheckUninitializedProperty("ActualWork");
			return (string)base.ObjectData.Properties["ActualWork"];
		}
		set
		{
			base.ObjectData.Properties["ActualWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ActualWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan ActualWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("ActualWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["ActualWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["ActualWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ActualWorkTimeSpan", value));
			}
		}
	}

	[Remote]
	public StatusApprovalType ApprovalStatus
	{
		get
		{
			CheckUninitializedProperty("ApprovalStatus");
			return (StatusApprovalType)base.ObjectData.Properties["ApprovalStatus"];
		}
	}

	[Remote]
	public string Comments
	{
		get
		{
			CheckUninitializedProperty("Comments");
			return (string)base.ObjectData.Properties["Comments"];
		}
		set
		{
			base.ObjectData.Properties["Comments"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Comments", value));
			}
		}
	}

	[Remote]
	public CustomFieldCollection CustomFields
	{
		get
		{
			CustomFieldCollection customFieldCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("CustomFields", out var value))
			{
				customFieldCollection = (CustomFieldCollection)value;
			}
			else
			{
				customFieldCollection = new CustomFieldCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "CustomFields"));
				base.ObjectData.ClientObjectProperties["CustomFields"] = customFieldCollection;
			}
			return customFieldCollection;
		}
	}

	[Remote]
	public DateTime Finish
	{
		get
		{
			CheckUninitializedProperty("Finish");
			return (DateTime)base.ObjectData.Properties["Finish"];
		}
		set
		{
			base.ObjectData.Properties["Finish"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Finish", value));
			}
		}
	}

	[Remote]
	public StatusAssignmentHistoryLineCollection History
	{
		get
		{
			StatusAssignmentHistoryLineCollection statusAssignmentHistoryLineCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("History", out var value))
			{
				statusAssignmentHistoryLineCollection = (StatusAssignmentHistoryLineCollection)value;
			}
			else
			{
				statusAssignmentHistoryLineCollection = new StatusAssignmentHistoryLineCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "History"));
				base.ObjectData.ClientObjectProperties["History"] = statusAssignmentHistoryLineCollection;
			}
			return statusAssignmentHistoryLineCollection;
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
	public bool IsConfirmed
	{
		get
		{
			CheckUninitializedProperty("IsConfirmed");
			return (bool)base.ObjectData.Properties["IsConfirmed"];
		}
		set
		{
			base.ObjectData.Properties["IsConfirmed"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsConfirmed", value));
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
	public string Overtime
	{
		get
		{
			CheckUninitializedProperty("Overtime");
			return (string)base.ObjectData.Properties["Overtime"];
		}
		set
		{
			base.ObjectData.Properties["Overtime"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Overtime", value));
			}
		}
	}

	[Remote]
	public TimeSpan OvertimeTimeSpan
	{
		get
		{
			CheckUninitializedProperty("OvertimeTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["OvertimeTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["OvertimeTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "OvertimeTimeSpan", value));
			}
		}
	}

	[Remote]
	public short PercentComplete
	{
		get
		{
			CheckUninitializedProperty("PercentComplete");
			return (short)base.ObjectData.Properties["PercentComplete"];
		}
		set
		{
			base.ObjectData.Properties["PercentComplete"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "PercentComplete", value));
			}
		}
	}

	[Remote]
	public PublishedProject Project
	{
		get
		{
			PublishedProject publishedProject;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Project", out var value))
			{
				publishedProject = (PublishedProject)value;
			}
			else
			{
				publishedProject = new PublishedProject(base.Context, new ObjectPathProperty(base.Context, base.Path, "Project"));
				base.ObjectData.ClientObjectProperties["Project"] = publishedProject;
			}
			return publishedProject;
		}
	}

	[Remote]
	public string RegularWork
	{
		get
		{
			CheckUninitializedProperty("RegularWork");
			return (string)base.ObjectData.Properties["RegularWork"];
		}
		set
		{
			base.ObjectData.Properties["RegularWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RegularWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan RegularWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("RegularWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["RegularWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["RegularWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RegularWorkTimeSpan", value));
			}
		}
	}

	[Remote]
	public string RemainingOvertime
	{
		get
		{
			CheckUninitializedProperty("RemainingOvertime");
			return (string)base.ObjectData.Properties["RemainingOvertime"];
		}
		set
		{
			base.ObjectData.Properties["RemainingOvertime"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RemainingOvertime", value));
			}
		}
	}

	[Remote]
	public TimeSpan RemainingOvertimeTimeSpan
	{
		get
		{
			CheckUninitializedProperty("RemainingOvertimeTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["RemainingOvertimeTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["RemainingOvertimeTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RemainingOvertimeTimeSpan", value));
			}
		}
	}

	[Remote]
	public string RemainingWork
	{
		get
		{
			CheckUninitializedProperty("RemainingWork");
			return (string)base.ObjectData.Properties["RemainingWork"];
		}
		set
		{
			base.ObjectData.Properties["RemainingWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RemainingWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan RemainingWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("RemainingWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["RemainingWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["RemainingWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RemainingWorkTimeSpan", value));
			}
		}
	}

	[Remote]
	public EnterpriseResource Resource
	{
		get
		{
			EnterpriseResource enterpriseResource;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Resource", out var value))
			{
				enterpriseResource = (EnterpriseResource)value;
			}
			else
			{
				enterpriseResource = new EnterpriseResource(base.Context, new ObjectPathProperty(base.Context, base.Path, "Resource"));
				base.ObjectData.ClientObjectProperties["Resource"] = enterpriseResource;
			}
			return enterpriseResource;
		}
	}

	[Remote]
	public DateTime Start
	{
		get
		{
			CheckUninitializedProperty("Start");
			return (DateTime)base.ObjectData.Properties["Start"];
		}
		set
		{
			base.ObjectData.Properties["Start"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Start", value));
			}
		}
	}

	[Remote]
	public StatusTask Task
	{
		get
		{
			StatusTask statusTask;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Task", out var value))
			{
				statusTask = (StatusTask)value;
			}
			else
			{
				statusTask = new StatusTask(base.Context, new ObjectPathProperty(base.Context, base.Path, "Task"));
				base.ObjectData.ClientObjectProperties["Task"] = statusTask;
			}
			return statusTask;
		}
	}

	[Remote]
	public string Work
	{
		get
		{
			CheckUninitializedProperty("Work");
			return (string)base.ObjectData.Properties["Work"];
		}
		set
		{
			base.ObjectData.Properties["Work"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Work", value));
			}
		}
	}

	[Remote]
	public TimeSpan WorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("WorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["WorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["WorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "WorkTimeSpan", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public StatusAssignment(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override void InitNonPropertyFieldFromJson(string peekedName, JsonReader reader)
	{
		KeyValuePair<string, object> keyValuePair = reader.ReadKeyValue();
		FieldValues[keyValuePair.Key] = keyValuePair.Value;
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
		case "ActualFinish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualFinish"] = reader.ReadDateTime();
			break;
		case "ActualOvertime":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualOvertime"] = reader.ReadString();
			break;
		case "ActualOvertimeTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualOvertimeTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "ActualStart":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualStart"] = reader.ReadDateTime();
			break;
		case "ActualWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualWork"] = reader.ReadString();
			break;
		case "ActualWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ActualWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "ApprovalStatus":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ApprovalStatus"] = reader.ReadEnum<StatusApprovalType>();
			break;
		case "Comments":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Comments"] = reader.ReadString();
			break;
		case "CustomFields":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("CustomFields", CustomFields, reader);
			CustomFields.FromJson(reader);
			break;
		case "Finish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Finish"] = reader.ReadDateTime();
			break;
		case "History":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("History", History, reader);
			History.FromJson(reader);
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "IsConfirmed":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsConfirmed"] = reader.ReadBoolean();
			break;
		case "Modified":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Modified"] = reader.ReadDateTime();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "Overtime":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Overtime"] = reader.ReadString();
			break;
		case "OvertimeTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OvertimeTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "PercentComplete":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PercentComplete"] = reader.ReadInt16();
			break;
		case "Project":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Project", Project, reader);
			Project.FromJson(reader);
			break;
		case "RegularWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RegularWork"] = reader.ReadString();
			break;
		case "RegularWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RegularWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "RemainingOvertime":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RemainingOvertime"] = reader.ReadString();
			break;
		case "RemainingOvertimeTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RemainingOvertimeTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "RemainingWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RemainingWork"] = reader.ReadString();
			break;
		case "RemainingWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RemainingWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "Resource":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Resource", Resource, reader);
			Resource.FromJson(reader);
			break;
		case "Start":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Start"] = reader.ReadDateTime();
			break;
		case "Task":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Task", Task, reader);
			Task.FromJson(reader);
			break;
		case "Work":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Work"] = reader.ReadString();
			break;
		case "WorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		}
		return flag;
	}

	[PseudoRemote]
	internal object GetFieldValue(string fieldName)
	{
		object value = null;
		if (FieldValues.TryGetValue(fieldName, out value))
		{
			return value;
		}
		throw new PropertyOrFieldNotInitializedException();
	}

	public override void RefreshLoad()
	{
		base.RefreshLoad();
		LoadExpandoFields();
	}

	protected override void LoadExpandoFields()
	{
		foreach (string key in FieldValues.Keys)
		{
			Retrieve(key);
		}
	}

	[Remote]
	internal void SetCustomFieldValue(string fieldName, object value)
	{
		ClientRuntimeContext context = base.Context;
		FieldValues[fieldName] = value;
		ClientAction query = new ClientActionInvokeMethod(this, "SetCustomFieldValue", new object[2] { fieldName, value });
		context?.AddQuery(query);
	}

	[Remote]
	public void SubmitStatusUpdates(string comment)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SubmitStatusUpdates", new object[1] { comment });
		context.AddQuery(query);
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
