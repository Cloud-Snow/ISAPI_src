using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.TimeSheet", ServerTypeId = "{172753f4-e546-48c5-acca-aa13d3b28c63}")]
public class TimeSheet : ClientObject
{
	[Remote]
	public string Comments
	{
		get
		{
			CheckUninitializedProperty("Comments");
			return (string)base.ObjectData.Properties["Comments"];
		}
	}

	[Remote]
	public User Creator
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Creator", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "Creator"));
				base.ObjectData.ClientObjectProperties["Creator"] = user;
			}
			return user;
		}
	}

	[Remote]
	public TimeSheetEntryMode EntryMode
	{
		get
		{
			CheckUninitializedProperty("EntryMode");
			return (TimeSheetEntryMode)base.ObjectData.Properties["EntryMode"];
		}
		set
		{
			base.ObjectData.Properties["EntryMode"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EntryMode", value));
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
	public bool IsControlledByOwner
	{
		get
		{
			CheckUninitializedProperty("IsControlledByOwner");
			return (bool)base.ObjectData.Properties["IsControlledByOwner"];
		}
		set
		{
			base.ObjectData.Properties["IsControlledByOwner"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsControlledByOwner", value));
			}
		}
	}

	[Remote]
	public bool IsProcessed
	{
		get
		{
			CheckUninitializedProperty("IsProcessed");
			return (bool)base.ObjectData.Properties["IsProcessed"];
		}
		set
		{
			base.ObjectData.Properties["IsProcessed"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsProcessed", value));
			}
		}
	}

	[Remote]
	public TimeSheetLineCollection Lines
	{
		get
		{
			TimeSheetLineCollection timeSheetLineCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Lines", out var value))
			{
				timeSheetLineCollection = (TimeSheetLineCollection)value;
			}
			else
			{
				timeSheetLineCollection = new TimeSheetLineCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Lines"));
				base.ObjectData.ClientObjectProperties["Lines"] = timeSheetLineCollection;
			}
			return timeSheetLineCollection;
		}
	}

	[Remote]
	public User Manager
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Manager", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "Manager"));
				base.ObjectData.ClientObjectProperties["Manager"] = user;
			}
			return user;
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
	public TimeSheetPeriod Period
	{
		get
		{
			TimeSheetPeriod timeSheetPeriod;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Period", out var value))
			{
				timeSheetPeriod = (TimeSheetPeriod)value;
			}
			else
			{
				timeSheetPeriod = new TimeSheetPeriod(base.Context, new ObjectPathProperty(base.Context, base.Path, "Period"));
				base.ObjectData.ClientObjectProperties["Period"] = timeSheetPeriod;
			}
			return timeSheetPeriod;
		}
	}

	[Remote]
	public TimeSheetStatus Status
	{
		get
		{
			CheckUninitializedProperty("Status");
			return (TimeSheetStatus)base.ObjectData.Properties["Status"];
		}
		set
		{
			base.ObjectData.Properties["Status"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Status", value));
			}
		}
	}

	[Remote]
	public string TotalActualWork
	{
		get
		{
			CheckUninitializedProperty("TotalActualWork");
			return (string)base.ObjectData.Properties["TotalActualWork"];
		}
		set
		{
			base.ObjectData.Properties["TotalActualWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TotalActualWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan TotalActualWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("TotalActualWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["TotalActualWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["TotalActualWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TotalActualWorkTimeSpan", value));
			}
		}
	}

	[Remote]
	public string TotalNonBillableOvertimeWork
	{
		get
		{
			CheckUninitializedProperty("TotalNonBillableOvertimeWork");
			return (string)base.ObjectData.Properties["TotalNonBillableOvertimeWork"];
		}
		set
		{
			base.ObjectData.Properties["TotalNonBillableOvertimeWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TotalNonBillableOvertimeWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan TotalNonBillableOvertimeWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("TotalNonBillableOvertimeWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["TotalNonBillableOvertimeWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["TotalNonBillableOvertimeWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TotalNonBillableOvertimeWorkTimeSpan", value));
			}
		}
	}

	[Remote]
	public string TotalNonBillableWork
	{
		get
		{
			CheckUninitializedProperty("TotalNonBillableWork");
			return (string)base.ObjectData.Properties["TotalNonBillableWork"];
		}
		set
		{
			base.ObjectData.Properties["TotalNonBillableWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TotalNonBillableWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan TotalNonBillableWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("TotalNonBillableWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["TotalNonBillableWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["TotalNonBillableWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TotalNonBillableWorkTimeSpan", value));
			}
		}
	}

	[Remote]
	public string TotalOvertimeWork
	{
		get
		{
			CheckUninitializedProperty("TotalOvertimeWork");
			return (string)base.ObjectData.Properties["TotalOvertimeWork"];
		}
		set
		{
			base.ObjectData.Properties["TotalOvertimeWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TotalOvertimeWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan TotalOvertimeWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("TotalOvertimeWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["TotalOvertimeWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["TotalOvertimeWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TotalOvertimeWorkTimeSpan", value));
			}
		}
	}

	[Remote]
	public string TotalWork
	{
		get
		{
			CheckUninitializedProperty("TotalWork");
			return (string)base.ObjectData.Properties["TotalWork"];
		}
		set
		{
			base.ObjectData.Properties["TotalWork"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TotalWork", value));
			}
		}
	}

	[Remote]
	public TimeSpan TotalWorkTimeSpan
	{
		get
		{
			CheckUninitializedProperty("TotalWorkTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["TotalWorkTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["TotalWorkTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TotalWorkTimeSpan", value));
			}
		}
	}

	[Remote]
	public byte WeekStartsOn
	{
		get
		{
			CheckUninitializedProperty("WeekStartsOn");
			return (byte)base.ObjectData.Properties["WeekStartsOn"];
		}
		set
		{
			base.ObjectData.Properties["WeekStartsOn"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "WeekStartsOn", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TimeSheet(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Comments":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Comments"] = reader.ReadString();
			break;
		case "Creator":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Creator", Creator, reader);
			Creator.FromJson(reader);
			break;
		case "EntryMode":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EntryMode"] = reader.ReadEnum<TimeSheetEntryMode>();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "IsControlledByOwner":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsControlledByOwner"] = reader.ReadBoolean();
			break;
		case "IsProcessed":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsProcessed"] = reader.ReadBoolean();
			break;
		case "Lines":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Lines", Lines, reader);
			Lines.FromJson(reader);
			break;
		case "Manager":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Manager", Manager, reader);
			Manager.FromJson(reader);
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "Period":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Period", Period, reader);
			Period.FromJson(reader);
			break;
		case "Status":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Status"] = reader.ReadEnum<TimeSheetStatus>();
			break;
		case "TotalActualWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TotalActualWork"] = reader.ReadString();
			break;
		case "TotalActualWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TotalActualWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "TotalNonBillableOvertimeWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TotalNonBillableOvertimeWork"] = reader.ReadString();
			break;
		case "TotalNonBillableOvertimeWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TotalNonBillableOvertimeWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "TotalNonBillableWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TotalNonBillableWork"] = reader.ReadString();
			break;
		case "TotalNonBillableWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TotalNonBillableWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "TotalOvertimeWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TotalOvertimeWork"] = reader.ReadString();
			break;
		case "TotalOvertimeWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TotalOvertimeWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "TotalWork":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TotalWork"] = reader.ReadString();
			break;
		case "TotalWorkTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TotalWorkTimeSpan"] = reader.ReadTimeSpan();
			break;
		case "WeekStartsOn":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WeekStartsOn"] = reader.ReadByte();
			break;
		}
		return flag;
	}

	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
		RefreshLoad();
	}

	[Remote]
	public void DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteObject", null);
		context.AddQuery(query);
	}

	[Remote]
	public void Submit(string comment)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Submit", new object[1] { comment });
		context.AddQuery(query);
	}

	[Remote]
	public void Recall()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Recall", null);
		context.AddQuery(query);
	}
}
