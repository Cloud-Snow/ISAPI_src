using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.TimeSheetWork", ServerTypeId = "{62b130e5-37af-4e26-854c-bb2feb846795}")]
public class TimeSheetWork : ClientObject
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
	public string Comment
	{
		get
		{
			CheckUninitializedProperty("Comment");
			return (string)base.ObjectData.Properties["Comment"];
		}
		set
		{
			base.ObjectData.Properties["Comment"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Comment", value));
			}
		}
	}

	[Remote]
	public DateTime End
	{
		get
		{
			CheckUninitializedProperty("End");
			return (DateTime)base.ObjectData.Properties["End"];
		}
		set
		{
			base.ObjectData.Properties["End"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "End", value));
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
	public string NonBillableOvertimeWork
	{
		get
		{
			CheckUninitializedProperty("NonBillableOvertimeWork");
			return (string)base.ObjectData.Properties["NonBillableOvertimeWork"];
		}
		set
		{
			base.ObjectData.Properties["NonBillableOvertimeWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "NonBillableOvertimeWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan NonBillableOvertimeWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("NonBillableOvertimeWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["NonBillableOvertimeWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["NonBillableOvertimeWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "NonBillableOvertimeWorkTimeSpan", value));
			}
		}
	}

	[Remote]
	public string NonBillableWork
	{
		get
		{
			CheckUninitializedProperty("NonBillableWork");
			return (string)base.ObjectData.Properties["NonBillableWork"];
		}
		set
		{
			base.ObjectData.Properties["NonBillableWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "NonBillableWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan NonBillableWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("NonBillableWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["NonBillableWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["NonBillableWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "NonBillableWorkTimeSpan", value));
			}
		}
	}

	[Remote]
	public string OvertimeWork
	{
		get
		{
			CheckUninitializedProperty("OvertimeWork");
			return (string)base.ObjectData.Properties["OvertimeWork"];
		}
		set
		{
			base.ObjectData.Properties["OvertimeWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "OvertimeWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan OvertimeWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("OvertimeWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["OvertimeWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["OvertimeWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "OvertimeWorkTimeSpan", value));
			}
		}
	}

	[Remote]
	public string PlannedWork
	{
		get
		{
			CheckUninitializedProperty("PlannedWork");
			return (string)base.ObjectData.Properties["PlannedWork"];
		}
		set
		{
			base.ObjectData.Properties["PlannedWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "PlannedWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan PlannedWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("PlannedWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["PlannedWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["PlannedWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "PlannedWorkTimeSpan", value));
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

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TimeSheetWork(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Comment":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Comment"] = reader.ReadString();
			break;
		case "End":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["End"] = reader.ReadDateTime();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "NonBillableOvertimeWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["NonBillableOvertimeWork"] = reader.ReadString();
			break;
		case "NonBillableOvertimeWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["NonBillableOvertimeWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "NonBillableWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["NonBillableWork"] = reader.ReadString();
			break;
		case "NonBillableWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["NonBillableWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "OvertimeWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OvertimeWork"] = reader.ReadString();
			break;
		case "OvertimeWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OvertimeWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "PlannedWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PlannedWork"] = reader.ReadString();
			break;
		case "PlannedWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PlannedWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "Start":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Start"] = reader.ReadDateTime();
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
