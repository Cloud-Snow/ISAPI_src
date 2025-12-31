using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.Calendar", ServerTypeId = "{6f9fee8d-874f-4440-9151-b84b537cab52}")]
public class Calendar : ClientObject
{
	[Remote]
	public CalendarExceptionCollection BaseCalendarExceptions
	{
		get
		{
			CalendarExceptionCollection calendarExceptionCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("BaseCalendarExceptions", out var value))
			{
				calendarExceptionCollection = (CalendarExceptionCollection)value;
			}
			else
			{
				calendarExceptionCollection = new CalendarExceptionCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "BaseCalendarExceptions"));
				base.ObjectData.ClientObjectProperties["BaseCalendarExceptions"] = calendarExceptionCollection;
			}
			return calendarExceptionCollection;
		}
	}

	[Remote]
	public DateTime Created
	{
		get
		{
			CheckUninitializedProperty("Created");
			return (DateTime)base.ObjectData.Properties["Created"];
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
	public bool IsStandardCalendar
	{
		get
		{
			CheckUninitializedProperty("IsStandardCalendar");
			return (bool)base.ObjectData.Properties["IsStandardCalendar"];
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
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Calendar(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "BaseCalendarExceptions":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("BaseCalendarExceptions", BaseCalendarExceptions, reader);
			BaseCalendarExceptions.FromJson(reader);
			break;
		case "Created":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Created"] = reader.ReadDateTime();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "IsStandardCalendar":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsStandardCalendar"] = reader.ReadBoolean();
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
		}
		return flag;
	}

	[Remote]
	public Calendar CopyTo(string name)
	{
		ClientRuntimeContext context = base.Context;
		Calendar calendar = new Calendar(context, new ObjectPathMethod(context, base.Path, "CopyTo", new object[1] { name }));
		calendar.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(calendar.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, calendar);
		context.AddQuery(objectIdentityQuery);
		return calendar;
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
