using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.TimePhase", ServerTypeId = "{da08f77a-6b33-4f26-91a4-a259405a6461}")]
public class TimePhase : ClientObject
{
	[Remote]
	public StatusAssignmentCollection Assignments
	{
		get
		{
			StatusAssignmentCollection statusAssignmentCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Assignments", out var value))
			{
				statusAssignmentCollection = (StatusAssignmentCollection)value;
			}
			else
			{
				statusAssignmentCollection = new StatusAssignmentCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Assignments"));
				base.ObjectData.ClientObjectProperties["Assignments"] = statusAssignmentCollection;
			}
			return statusAssignmentCollection;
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
	public DateTime Start
	{
		get
		{
			CheckUninitializedProperty("Start");
			return (DateTime)base.ObjectData.Properties["Start"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TimePhase(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Assignments":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Assignments", Assignments, reader);
			Assignments.FromJson(reader);
			break;
		case "End":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["End"] = reader.ReadDateTime();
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
