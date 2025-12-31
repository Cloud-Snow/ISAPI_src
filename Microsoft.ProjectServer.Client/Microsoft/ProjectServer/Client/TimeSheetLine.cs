using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.TimeSheetLine", ServerTypeId = "{826c23f5-fd62-4ffa-9236-8c3916ad1a62}")]
public class TimeSheetLine : ClientObject
{
	[Remote]
	public PublishedAssignment Assignment
	{
		get
		{
			PublishedAssignment publishedAssignment;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Assignment", out var value))
			{
				publishedAssignment = (PublishedAssignment)value;
			}
			else
			{
				publishedAssignment = new PublishedAssignment(base.Context, new ObjectPathProperty(base.Context, base.Path, "Assignment"));
				base.ObjectData.ClientObjectProperties["Assignment"] = publishedAssignment;
			}
			return publishedAssignment;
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
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public TimeSheetLineClass LineClass
	{
		get
		{
			CheckUninitializedProperty("LineClass");
			return (TimeSheetLineClass)base.ObjectData.Properties["LineClass"];
		}
		set
		{
			base.ObjectData.Properties["LineClass"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LineClass", value));
			}
		}
	}

	[Remote]
	public string ProjectName
	{
		get
		{
			CheckUninitializedProperty("ProjectName");
			return (string)base.ObjectData.Properties["ProjectName"];
		}
	}

	[Remote]
	public TimeSheetLineStatus Status
	{
		get
		{
			CheckUninitializedProperty("Status");
			return (TimeSheetLineStatus)base.ObjectData.Properties["Status"];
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
	public string TaskName
	{
		get
		{
			CheckUninitializedProperty("TaskName");
			return (string)base.ObjectData.Properties["TaskName"];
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

	[Remote]
	public string TotalWork
	{
		get
		{
			CheckUninitializedProperty("TotalWork");
			return (string)base.ObjectData.Properties["TotalWork"];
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
	}

	[Remote]
	public TimeSheetValidationType ValidationType
	{
		get
		{
			CheckUninitializedProperty("ValidationType");
			return (TimeSheetValidationType)base.ObjectData.Properties["ValidationType"];
		}
	}

	[Remote]
	public TimeSheetWorkCollection Work
	{
		get
		{
			TimeSheetWorkCollection timeSheetWorkCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Work", out var value))
			{
				timeSheetWorkCollection = (TimeSheetWorkCollection)value;
			}
			else
			{
				timeSheetWorkCollection = new TimeSheetWorkCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Work"));
				base.ObjectData.ClientObjectProperties["Work"] = timeSheetWorkCollection;
			}
			return timeSheetWorkCollection;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TimeSheetLine(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Assignment":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Assignment", Assignment, reader);
			Assignment.FromJson(reader);
			break;
		case "Comment":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Comment"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "LineClass":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LineClass"] = reader.ReadEnum<TimeSheetLineClass>();
			break;
		case "ProjectName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ProjectName"] = reader.ReadString();
			break;
		case "Status":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Status"] = reader.ReadEnum<TimeSheetLineStatus>();
			break;
		case "TaskName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TaskName"] = reader.ReadString();
			break;
		case "TimeSheet":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TimeSheet", TimeSheet, reader);
			TimeSheet.FromJson(reader);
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
		case "ValidationType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ValidationType"] = reader.ReadEnum<TimeSheetValidationType>();
			break;
		case "Work":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Work", Work, reader);
			Work.FromJson(reader);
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

	[Remote]
	public void Submit(string comment)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Submit", new object[1] { comment });
		context.AddQuery(query);
	}
}
