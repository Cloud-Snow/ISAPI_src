using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.CalendarException", ServerTypeId = "{f5c870df-3a46-4f7e-b38b-0f8f21f0ecff}")]
public class CalendarException : ClientObject
{
	[Remote]
	public Calendar Calendar
	{
		get
		{
			Calendar calendar;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Calendar", out var value))
			{
				calendar = (Calendar)value;
			}
			else
			{
				calendar = new Calendar(base.Context, new ObjectPathProperty(base.Context, base.Path, "Calendar"));
				base.ObjectData.ClientObjectProperties["Calendar"] = calendar;
			}
			return calendar;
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
	public string Name
	{
		get
		{
			CheckUninitializedProperty("Name");
			return (string)base.ObjectData.Properties["Name"];
		}
	}

	[Remote]
	public CalendarRecurrenceDays RecurrenceDays
	{
		get
		{
			CheckUninitializedProperty("RecurrenceDays");
			return (CalendarRecurrenceDays)base.ObjectData.Properties["RecurrenceDays"];
		}
	}

	[Remote]
	public int RecurrenceFrequency
	{
		get
		{
			CheckUninitializedProperty("RecurrenceFrequency");
			return (int)base.ObjectData.Properties["RecurrenceFrequency"];
		}
	}

	[Remote]
	public int RecurrenceMonth
	{
		get
		{
			CheckUninitializedProperty("RecurrenceMonth");
			return (int)base.ObjectData.Properties["RecurrenceMonth"];
		}
	}

	[Remote]
	public int RecurrenceMonthDay
	{
		get
		{
			CheckUninitializedProperty("RecurrenceMonthDay");
			return (int)base.ObjectData.Properties["RecurrenceMonthDay"];
		}
	}

	[Remote]
	public CalendarRecurrenceType RecurrenceType
	{
		get
		{
			CheckUninitializedProperty("RecurrenceType");
			return (CalendarRecurrenceType)base.ObjectData.Properties["RecurrenceType"];
		}
	}

	[Remote]
	public CalendarRecurrenceWeek RecurrenceWeek
	{
		get
		{
			CheckUninitializedProperty("RecurrenceWeek");
			return (CalendarRecurrenceWeek)base.ObjectData.Properties["RecurrenceWeek"];
		}
	}

	[Remote]
	public int Shift1Finish
	{
		get
		{
			CheckUninitializedProperty("Shift1Finish");
			return (int)base.ObjectData.Properties["Shift1Finish"];
		}
	}

	[Remote]
	public int Shift1Start
	{
		get
		{
			CheckUninitializedProperty("Shift1Start");
			return (int)base.ObjectData.Properties["Shift1Start"];
		}
	}

	[Remote]
	public int Shift2Finish
	{
		get
		{
			CheckUninitializedProperty("Shift2Finish");
			return (int)base.ObjectData.Properties["Shift2Finish"];
		}
	}

	[Remote]
	public int Shift2Start
	{
		get
		{
			CheckUninitializedProperty("Shift2Start");
			return (int)base.ObjectData.Properties["Shift2Start"];
		}
	}

	[Remote]
	public int Shift3Finish
	{
		get
		{
			CheckUninitializedProperty("Shift3Finish");
			return (int)base.ObjectData.Properties["Shift3Finish"];
		}
	}

	[Remote]
	public int Shift3Start
	{
		get
		{
			CheckUninitializedProperty("Shift3Start");
			return (int)base.ObjectData.Properties["Shift3Start"];
		}
	}

	[Remote]
	public int Shift4Finish
	{
		get
		{
			CheckUninitializedProperty("Shift4Finish");
			return (int)base.ObjectData.Properties["Shift4Finish"];
		}
	}

	[Remote]
	public int Shift4Start
	{
		get
		{
			CheckUninitializedProperty("Shift4Start");
			return (int)base.ObjectData.Properties["Shift4Start"];
		}
	}

	[Remote]
	public int Shift5Finish
	{
		get
		{
			CheckUninitializedProperty("Shift5Finish");
			return (int)base.ObjectData.Properties["Shift5Finish"];
		}
	}

	[Remote]
	public int Shift5Start
	{
		get
		{
			CheckUninitializedProperty("Shift5Start");
			return (int)base.ObjectData.Properties["Shift5Start"];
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
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public CalendarException(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Calendar":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Calendar", Calendar, reader);
			Calendar.FromJson(reader);
			break;
		case "Finish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Finish"] = reader.ReadDateTime();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadInt32();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "RecurrenceDays":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RecurrenceDays"] = reader.ReadEnum<CalendarRecurrenceDays>();
			break;
		case "RecurrenceFrequency":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RecurrenceFrequency"] = reader.ReadInt32();
			break;
		case "RecurrenceMonth":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RecurrenceMonth"] = reader.ReadInt32();
			break;
		case "RecurrenceMonthDay":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RecurrenceMonthDay"] = reader.ReadInt32();
			break;
		case "RecurrenceType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RecurrenceType"] = reader.ReadEnum<CalendarRecurrenceType>();
			break;
		case "RecurrenceWeek":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RecurrenceWeek"] = reader.ReadEnum<CalendarRecurrenceWeek>();
			break;
		case "Shift1Finish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Shift1Finish"] = reader.ReadInt32();
			break;
		case "Shift1Start":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Shift1Start"] = reader.ReadInt32();
			break;
		case "Shift2Finish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Shift2Finish"] = reader.ReadInt32();
			break;
		case "Shift2Start":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Shift2Start"] = reader.ReadInt32();
			break;
		case "Shift3Finish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Shift3Finish"] = reader.ReadInt32();
			break;
		case "Shift3Start":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Shift3Start"] = reader.ReadInt32();
			break;
		case "Shift4Finish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Shift4Finish"] = reader.ReadInt32();
			break;
		case "Shift4Start":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Shift4Start"] = reader.ReadInt32();
			break;
		case "Shift5Finish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Shift5Finish"] = reader.ReadInt32();
			break;
		case "Shift5Start":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Shift5Start"] = reader.ReadInt32();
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
	public virtual void DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteObject", null);
		context.AddQuery(query);
		RemoveFromParentCollection();
	}
}
