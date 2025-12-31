using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.PlanAssignmentInterval", ServerTypeId = "{5b910c05-3979-4777-be8b-32caef97537c}")]
public class PlanAssignmentInterval : ClientObject
{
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
	public DateTime End
	{
		get
		{
			CheckUninitializedProperty("End");
			return (DateTime)base.ObjectData.Properties["End"];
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

	[EditorBrowsable(EditorBrowsableState.Never)]
	public PlanAssignmentInterval(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "End":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["End"] = reader.ReadDateTime();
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
		}
		return flag;
	}
}
