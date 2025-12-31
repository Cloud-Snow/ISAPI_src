using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FieldDateTime", ServerTypeId = "{4f9dc9b4-d900-40eb-94b9-008abbfb22e1}")]
public class FieldDateTime : Field
{
	[Remote]
	public CalendarType DateTimeCalendarType
	{
		get
		{
			CheckUninitializedProperty("DateTimeCalendarType");
			return (CalendarType)base.ObjectData.Properties["DateTimeCalendarType"];
		}
		set
		{
			base.ObjectData.Properties["DateTimeCalendarType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DateTimeCalendarType", value));
			}
		}
	}

	[Remote]
	public DateTimeFieldFormatType DisplayFormat
	{
		get
		{
			CheckUninitializedProperty("DisplayFormat");
			return (DateTimeFieldFormatType)base.ObjectData.Properties["DisplayFormat"];
		}
		set
		{
			base.ObjectData.Properties["DisplayFormat"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DisplayFormat", value));
			}
		}
	}

	[Remote]
	public DateTimeFieldFriendlyFormatType FriendlyDisplayFormat
	{
		get
		{
			CheckUninitializedProperty("FriendlyDisplayFormat");
			return (DateTimeFieldFriendlyFormatType)base.ObjectData.Properties["FriendlyDisplayFormat"];
		}
		set
		{
			base.ObjectData.Properties["FriendlyDisplayFormat"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "FriendlyDisplayFormat", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public FieldDateTime(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "DateTimeCalendarType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DateTimeCalendarType"] = reader.ReadEnum<CalendarType>();
			break;
		case "DisplayFormat":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DisplayFormat"] = reader.ReadEnum<DateTimeFieldFormatType>();
			break;
		case "FriendlyDisplayFormat":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FriendlyDisplayFormat"] = reader.ReadEnum<DateTimeFieldFriendlyFormatType>();
			break;
		}
		return flag;
	}
}
