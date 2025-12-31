using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.TimeSheetPeriod", ServerTypeId = "{a16076f0-f988-42c9-a1bd-681b06462611}")]
public class TimeSheetPeriod : ClientObject
{
	[Remote]
	public DateTime End
	{
		get
		{
			CheckUninitializedProperty("End");
			return (DateTime)base.ObjectData.Properties["End"];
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

	[Remote]
	public TimeSheet TimeSheet
	{
		get
		{
			TimeSheet timeSheet;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TimeSheet", out var value))
			{
				timeSheet = (TimeSheet)value;
			}
			else
			{
				timeSheet = new TimeSheet(base.Context, new ObjectPathProperty(base.Context, base.Path, "TimeSheet"));
				base.ObjectData.ClientObjectProperties["TimeSheet"] = timeSheet;
			}
			return timeSheet;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TimeSheetPeriod(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "Start":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Start"] = reader.ReadDateTime();
			break;
		case "TimeSheet":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TimeSheet", TimeSheet, reader);
			TimeSheet.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public TimeSheet CreateTimeSheet()
	{
		ClientRuntimeContext context = base.Context;
		return new TimeSheet(context, new ObjectPathMethod(context, base.Path, "CreateTimeSheet", null));
	}
}
