using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.RegionalSettings", ServerTypeId = "{84c424a9-a1d6-46ba-8398-c46257ecd25b}")]
public class RegionalSettings : ClientObject
{
	[Remote]
	public short AdjustHijriDays
	{
		get
		{
			CheckUninitializedProperty("AdjustHijriDays");
			return (short)base.ObjectData.Properties["AdjustHijriDays"];
		}
		set
		{
			base.ObjectData.Properties["AdjustHijriDays"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AdjustHijriDays", value));
			}
		}
	}

	[Remote]
	public short AlternateCalendarType
	{
		get
		{
			CheckUninitializedProperty("AlternateCalendarType");
			return (short)base.ObjectData.Properties["AlternateCalendarType"];
		}
		set
		{
			base.ObjectData.Properties["AlternateCalendarType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AlternateCalendarType", value));
			}
		}
	}

	[Remote]
	public string AM
	{
		get
		{
			CheckUninitializedProperty("AM");
			return (string)base.ObjectData.Properties["AM"];
		}
	}

	[Remote]
	public short CalendarType
	{
		get
		{
			CheckUninitializedProperty("CalendarType");
			return (short)base.ObjectData.Properties["CalendarType"];
		}
		set
		{
			base.ObjectData.Properties["CalendarType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CalendarType", value));
			}
		}
	}

	[Remote]
	public short Collation
	{
		get
		{
			CheckUninitializedProperty("Collation");
			return (short)base.ObjectData.Properties["Collation"];
		}
		set
		{
			base.ObjectData.Properties["Collation"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Collation", value));
			}
		}
	}

	[Remote]
	public uint CollationLCID
	{
		get
		{
			CheckUninitializedProperty("CollationLCID");
			return (uint)base.ObjectData.Properties["CollationLCID"];
		}
	}

	[Remote]
	public uint DateFormat
	{
		get
		{
			CheckUninitializedProperty("DateFormat");
			return (uint)base.ObjectData.Properties["DateFormat"];
		}
	}

	[Remote]
	public string DateSeparator
	{
		get
		{
			CheckUninitializedProperty("DateSeparator");
			return (string)base.ObjectData.Properties["DateSeparator"];
		}
	}

	[Remote]
	public string DecimalSeparator
	{
		get
		{
			CheckUninitializedProperty("DecimalSeparator");
			return (string)base.ObjectData.Properties["DecimalSeparator"];
		}
	}

	[Remote]
	public string DigitGrouping
	{
		get
		{
			CheckUninitializedProperty("DigitGrouping");
			return (string)base.ObjectData.Properties["DigitGrouping"];
		}
	}

	[Remote]
	public uint FirstDayOfWeek
	{
		get
		{
			CheckUninitializedProperty("FirstDayOfWeek");
			return (uint)base.ObjectData.Properties["FirstDayOfWeek"];
		}
		set
		{
			base.ObjectData.Properties["FirstDayOfWeek"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "FirstDayOfWeek", value));
			}
		}
	}

	[Remote]
	public short FirstWeekOfYear
	{
		get
		{
			CheckUninitializedProperty("FirstWeekOfYear");
			return (short)base.ObjectData.Properties["FirstWeekOfYear"];
		}
		set
		{
			base.ObjectData.Properties["FirstWeekOfYear"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "FirstWeekOfYear", value));
			}
		}
	}

	[Remote]
	public bool IsEastAsia
	{
		get
		{
			CheckUninitializedProperty("IsEastAsia");
			return (bool)base.ObjectData.Properties["IsEastAsia"];
		}
	}

	[Remote]
	public bool IsRightToLeft
	{
		get
		{
			CheckUninitializedProperty("IsRightToLeft");
			return (bool)base.ObjectData.Properties["IsRightToLeft"];
		}
	}

	[Remote]
	public bool IsUIRightToLeft
	{
		get
		{
			CheckUninitializedProperty("IsUIRightToLeft");
			return (bool)base.ObjectData.Properties["IsUIRightToLeft"];
		}
	}

	[Remote]
	public string ListSeparator
	{
		get
		{
			CheckUninitializedProperty("ListSeparator");
			return (string)base.ObjectData.Properties["ListSeparator"];
		}
	}

	[Remote]
	public uint LocaleId
	{
		get
		{
			CheckUninitializedProperty("LocaleId");
			return (uint)base.ObjectData.Properties["LocaleId"];
		}
		set
		{
			base.ObjectData.Properties["LocaleId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LocaleId", value));
			}
		}
	}

	[Remote]
	public string NegativeSign
	{
		get
		{
			CheckUninitializedProperty("NegativeSign");
			return (string)base.ObjectData.Properties["NegativeSign"];
		}
	}

	[Remote]
	public uint NegNumberMode
	{
		get
		{
			CheckUninitializedProperty("NegNumberMode");
			return (uint)base.ObjectData.Properties["NegNumberMode"];
		}
	}

	[Remote]
	public string PM
	{
		get
		{
			CheckUninitializedProperty("PM");
			return (string)base.ObjectData.Properties["PM"];
		}
	}

	[Remote]
	public string PositiveSign
	{
		get
		{
			CheckUninitializedProperty("PositiveSign");
			return (string)base.ObjectData.Properties["PositiveSign"];
		}
	}

	[Remote]
	public bool ShowWeeks
	{
		get
		{
			CheckUninitializedProperty("ShowWeeks");
			return (bool)base.ObjectData.Properties["ShowWeeks"];
		}
		set
		{
			base.ObjectData.Properties["ShowWeeks"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ShowWeeks", value));
			}
		}
	}

	[Remote]
	public string ThousandSeparator
	{
		get
		{
			CheckUninitializedProperty("ThousandSeparator");
			return (string)base.ObjectData.Properties["ThousandSeparator"];
		}
	}

	[Remote]
	public bool Time24
	{
		get
		{
			CheckUninitializedProperty("Time24");
			return (bool)base.ObjectData.Properties["Time24"];
		}
		set
		{
			base.ObjectData.Properties["Time24"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Time24", value));
			}
		}
	}

	[Remote]
	public uint TimeMarkerPosition
	{
		get
		{
			CheckUninitializedProperty("TimeMarkerPosition");
			return (uint)base.ObjectData.Properties["TimeMarkerPosition"];
		}
	}

	[Remote]
	public string TimeSeparator
	{
		get
		{
			CheckUninitializedProperty("TimeSeparator");
			return (string)base.ObjectData.Properties["TimeSeparator"];
		}
	}

	[Remote]
	public TimeZone TimeZone
	{
		get
		{
			TimeZone timeZone;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TimeZone", out var value))
			{
				timeZone = (TimeZone)value;
			}
			else
			{
				timeZone = new TimeZone(base.Context, new ObjectPathProperty(base.Context, base.Path, "TimeZone"));
				base.ObjectData.ClientObjectProperties["TimeZone"] = timeZone;
			}
			return timeZone;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["TimeZone"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TimeZone", value));
			}
		}
	}

	[Remote]
	public TimeZoneCollection TimeZones
	{
		get
		{
			TimeZoneCollection timeZoneCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TimeZones", out var value))
			{
				timeZoneCollection = (TimeZoneCollection)value;
			}
			else
			{
				timeZoneCollection = new TimeZoneCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "TimeZones"));
				base.ObjectData.ClientObjectProperties["TimeZones"] = timeZoneCollection;
			}
			return timeZoneCollection;
		}
	}

	[Remote]
	public short WorkDayEndHour
	{
		get
		{
			CheckUninitializedProperty("WorkDayEndHour");
			return (short)base.ObjectData.Properties["WorkDayEndHour"];
		}
		set
		{
			base.ObjectData.Properties["WorkDayEndHour"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "WorkDayEndHour", value));
			}
		}
	}

	[Remote]
	public short WorkDays
	{
		get
		{
			CheckUninitializedProperty("WorkDays");
			return (short)base.ObjectData.Properties["WorkDays"];
		}
		set
		{
			base.ObjectData.Properties["WorkDays"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "WorkDays", value));
			}
		}
	}

	[Remote]
	public short WorkDayStartHour
	{
		get
		{
			CheckUninitializedProperty("WorkDayStartHour");
			return (short)base.ObjectData.Properties["WorkDayStartHour"];
		}
		set
		{
			base.ObjectData.Properties["WorkDayStartHour"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "WorkDayStartHour", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public RegionalSettings(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AdjustHijriDays":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AdjustHijriDays"] = reader.ReadInt16();
			break;
		case "AlternateCalendarType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AlternateCalendarType"] = reader.ReadInt16();
			break;
		case "AM":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AM"] = reader.ReadString();
			break;
		case "CalendarType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CalendarType"] = reader.ReadInt16();
			break;
		case "Collation":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Collation"] = reader.ReadInt16();
			break;
		case "CollationLCID":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CollationLCID"] = reader.ReadUInt32();
			break;
		case "DateFormat":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DateFormat"] = reader.ReadUInt32();
			break;
		case "DateSeparator":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DateSeparator"] = reader.ReadString();
			break;
		case "DecimalSeparator":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DecimalSeparator"] = reader.ReadString();
			break;
		case "DigitGrouping":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DigitGrouping"] = reader.ReadString();
			break;
		case "FirstDayOfWeek":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FirstDayOfWeek"] = reader.ReadUInt32();
			break;
		case "FirstWeekOfYear":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FirstWeekOfYear"] = reader.ReadInt16();
			break;
		case "IsEastAsia":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsEastAsia"] = reader.ReadBoolean();
			break;
		case "IsRightToLeft":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsRightToLeft"] = reader.ReadBoolean();
			break;
		case "IsUIRightToLeft":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsUIRightToLeft"] = reader.ReadBoolean();
			break;
		case "ListSeparator":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ListSeparator"] = reader.ReadString();
			break;
		case "LocaleId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LocaleId"] = reader.ReadUInt32();
			break;
		case "NegativeSign":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["NegativeSign"] = reader.ReadString();
			break;
		case "NegNumberMode":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["NegNumberMode"] = reader.ReadUInt32();
			break;
		case "PM":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PM"] = reader.ReadString();
			break;
		case "PositiveSign":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PositiveSign"] = reader.ReadString();
			break;
		case "ShowWeeks":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ShowWeeks"] = reader.ReadBoolean();
			break;
		case "ThousandSeparator":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ThousandSeparator"] = reader.ReadString();
			break;
		case "Time24":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Time24"] = reader.ReadBoolean();
			break;
		case "TimeMarkerPosition":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TimeMarkerPosition"] = reader.ReadUInt32();
			break;
		case "TimeSeparator":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TimeSeparator"] = reader.ReadString();
			break;
		case "TimeZone":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TimeZone", TimeZone, reader);
			TimeZone.FromJson(reader);
			break;
		case "TimeZones":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TimeZones", TimeZones, reader);
			TimeZones.FromJson(reader);
			break;
		case "WorkDayEndHour":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WorkDayEndHour"] = reader.ReadInt16();
			break;
		case "WorkDays":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WorkDays"] = reader.ReadInt16();
			break;
		case "WorkDayStartHour":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WorkDayStartHour"] = reader.ReadInt16();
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
	}
}
