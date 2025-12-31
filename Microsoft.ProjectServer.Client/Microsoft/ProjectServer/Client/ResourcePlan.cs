using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.ResourcePlan", ServerTypeId = "{bc48b6f5-3436-4e16-8d29-f1f8872b878b}")]
public class ResourcePlan : ClientObject
{
	[Remote]
	public PlanAssignmentCollection Assignments
	{
		get
		{
			PlanAssignmentCollection planAssignmentCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Assignments", out var value))
			{
				planAssignmentCollection = (PlanAssignmentCollection)value;
			}
			else
			{
				planAssignmentCollection = new PlanAssignmentCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Assignments"));
				base.ObjectData.ClientObjectProperties["Assignments"] = planAssignmentCollection;
			}
			return planAssignmentCollection;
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
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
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
	public DateTime UtilizationDate
	{
		get
		{
			CheckUninitializedProperty("UtilizationDate");
			return (DateTime)base.ObjectData.Properties["UtilizationDate"];
		}
		set
		{
			base.ObjectData.Properties["UtilizationDate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "UtilizationDate", value));
			}
		}
	}

	[Remote]
	public UtilizationType UtilizationType
	{
		get
		{
			CheckUninitializedProperty("UtilizationType");
			return (UtilizationType)base.ObjectData.Properties["UtilizationType"];
		}
		set
		{
			base.ObjectData.Properties["UtilizationType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "UtilizationType", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ResourcePlan(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Finish":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Finish"] = reader.ReadDateTime();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "Start":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Start"] = reader.ReadDateTime();
			break;
		case "UtilizationDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UtilizationDate"] = reader.ReadDateTime();
			break;
		case "UtilizationType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UtilizationType"] = reader.ReadEnum<UtilizationType>();
			break;
		}
		return flag;
	}

	[Remote]
	public QueueJob Update()
	{
		ClientRuntimeContext context = base.Context;
		return new QueueJob(context, new ObjectPathMethod(context, base.Path, "Update", null));
	}

	[Remote]
	public QueueJob Publish()
	{
		ClientRuntimeContext context = base.Context;
		return new QueueJob(context, new ObjectPathMethod(context, base.Path, "Publish", null));
	}

	[Remote]
	public QueueJob ForceCheckIn()
	{
		ClientRuntimeContext context = base.Context;
		return new QueueJob(context, new ObjectPathMethod(context, base.Path, "ForceCheckIn", null));
	}

	[Remote]
	public QueueJob DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		return new QueueJob(context, new ObjectPathMethod(context, base.Path, "DeleteObject", null));
	}
}
