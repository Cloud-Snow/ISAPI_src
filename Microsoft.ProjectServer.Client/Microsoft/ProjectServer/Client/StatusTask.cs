using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.StatusTask", ServerTypeId = "{cfadbef1-75e7-4a58-a7c8-9d5fd7de8ebf}")]
public class StatusTask : ClientObject
{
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
	public DateTime Deadline
	{
		get
		{
			CheckUninitializedProperty("Deadline");
			return (DateTime)base.ObjectData.Properties["Deadline"];
		}
		set
		{
			base.ObjectData.Properties["Deadline"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Deadline", value));
			}
		}
	}

	[Remote]
	public string Duration
	{
		get
		{
			CheckUninitializedProperty("Duration");
			return (string)base.ObjectData.Properties["Duration"];
		}
		set
		{
			base.ObjectData.Properties["Duration"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Duration", value));
			}
		}
	}

	[Remote]
	public TimeSpan DurationTimeSpan
	{
		get
		{
			CheckUninitializedProperty("DurationTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["DurationTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["DurationTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DurationTimeSpan", value));
			}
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
	public short PercentWorkComplete
	{
		get
		{
			CheckUninitializedProperty("PercentWorkComplete");
			return (short)base.ObjectData.Properties["PercentWorkComplete"];
		}
		set
		{
			base.ObjectData.Properties["PercentWorkComplete"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "PercentWorkComplete", value));
			}
		}
	}

	[Remote]
	public short PhysicalPercentComplete
	{
		get
		{
			CheckUninitializedProperty("PhysicalPercentComplete");
			return (short)base.ObjectData.Properties["PhysicalPercentComplete"];
		}
		set
		{
			base.ObjectData.Properties["PhysicalPercentComplete"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "PhysicalPercentComplete", value));
			}
		}
	}

	[Remote]
	public Guid ProjectTaskId
	{
		get
		{
			CheckUninitializedProperty("ProjectTaskId");
			return (Guid)base.ObjectData.Properties["ProjectTaskId"];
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
	public string RemainingDuration
	{
		get
		{
			CheckUninitializedProperty("RemainingDuration");
			return (string)base.ObjectData.Properties["RemainingDuration"];
		}
		set
		{
			base.ObjectData.Properties["RemainingDuration"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RemainingDuration", value));
			}
		}
	}

	[Remote]
	public TimeSpan RemainingDurationTimeSpan
	{
		get
		{
			CheckUninitializedProperty("RemainingDurationTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["RemainingDurationTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["RemainingDurationTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RemainingDurationTimeSpan", value));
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
	public DateTime Resume
	{
		get
		{
			CheckUninitializedProperty("Resume");
			return (DateTime)base.ObjectData.Properties["Resume"];
		}
		set
		{
			base.ObjectData.Properties["Resume"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Resume", value));
			}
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
	public StatusTask(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Deadline":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Deadline"] = reader.ReadDateTime();
			break;
		case "Duration":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Duration"] = reader.ReadString();
			break;
		case "DurationTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DurationTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "Finish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Finish"] = reader.ReadDateTime();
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
		case "PercentWorkComplete":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PercentWorkComplete"] = reader.ReadInt16();
			break;
		case "PhysicalPercentComplete":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PhysicalPercentComplete"] = reader.ReadInt16();
			break;
		case "ProjectTaskId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ProjectTaskId"] = reader.ReadGuid();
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
		case "RemainingDuration":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RemainingDuration"] = reader.ReadString();
			break;
		case "RemainingDurationTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RemainingDurationTimeSpan"] = reader.ReadTimeSpan();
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
		case "Resume":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Resume"] = reader.ReadDateTime();
			break;
		case "Start":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Start"] = reader.ReadDateTime();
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
}
