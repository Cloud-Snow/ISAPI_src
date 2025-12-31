using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.Stage", ServerTypeId = "{d45d3ac9-ceb1-4a08-be32-ef74573a02e9}")]
public class Stage : ClientObject
{
	[Remote]
	public StrategicImpactBehavior Behavior
	{
		get
		{
			CheckUninitializedProperty("Behavior");
			return (StrategicImpactBehavior)base.ObjectData.Properties["Behavior"];
		}
		set
		{
			base.ObjectData.Properties["Behavior"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Behavior", value));
			}
		}
	}

	[Remote]
	public bool CheckInRequired
	{
		get
		{
			CheckUninitializedProperty("CheckInRequired");
			return (bool)base.ObjectData.Properties["CheckInRequired"];
		}
		set
		{
			base.ObjectData.Properties["CheckInRequired"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CheckInRequired", value));
			}
		}
	}

	[Remote]
	public StageCustomFieldCollection CustomFields
	{
		get
		{
			StageCustomFieldCollection stageCustomFieldCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("CustomFields", out var value))
			{
				stageCustomFieldCollection = (StageCustomFieldCollection)value;
			}
			else
			{
				stageCustomFieldCollection = new StageCustomFieldCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "CustomFields"));
				base.ObjectData.ClientObjectProperties["CustomFields"] = stageCustomFieldCollection;
			}
			return stageCustomFieldCollection;
		}
	}

	[Remote]
	public string Description
	{
		get
		{
			CheckUninitializedProperty("Description");
			return (string)base.ObjectData.Properties["Description"];
		}
		set
		{
			base.ObjectData.Properties["Description"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Description", value));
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
	public Phase Phase
	{
		get
		{
			Phase phase;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Phase", out var value))
			{
				phase = (Phase)value;
			}
			else
			{
				phase = new Phase(base.Context, new ObjectPathProperty(base.Context, base.Path, "Phase"));
				base.ObjectData.ClientObjectProperties["Phase"] = phase;
			}
			return phase;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["Phase"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Phase", value));
			}
		}
	}

	[Remote]
	public StageDetailPageCollection ProjectDetailPages
	{
		get
		{
			StageDetailPageCollection stageDetailPageCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ProjectDetailPages", out var value))
			{
				stageDetailPageCollection = (StageDetailPageCollection)value;
			}
			else
			{
				stageDetailPageCollection = new StageDetailPageCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "ProjectDetailPages"));
				base.ObjectData.ClientObjectProperties["ProjectDetailPages"] = stageDetailPageCollection;
			}
			return stageDetailPageCollection;
		}
	}

	[Remote]
	public string SubmitDescription
	{
		get
		{
			CheckUninitializedProperty("SubmitDescription");
			return (string)base.ObjectData.Properties["SubmitDescription"];
		}
		set
		{
			base.ObjectData.Properties["SubmitDescription"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SubmitDescription", value));
			}
		}
	}

	[Remote]
	public ProjectDetailPage WorkflowStatusPage
	{
		get
		{
			ProjectDetailPage projectDetailPage;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("WorkflowStatusPage", out var value))
			{
				projectDetailPage = (ProjectDetailPage)value;
			}
			else
			{
				projectDetailPage = new ProjectDetailPage(base.Context, new ObjectPathProperty(base.Context, base.Path, "WorkflowStatusPage"));
				base.ObjectData.ClientObjectProperties["WorkflowStatusPage"] = projectDetailPage;
			}
			return projectDetailPage;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["WorkflowStatusPage"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "WorkflowStatusPage", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Stage(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Behavior":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Behavior"] = reader.ReadEnum<StrategicImpactBehavior>();
			break;
		case "CheckInRequired":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CheckInRequired"] = reader.ReadBoolean();
			break;
		case "CustomFields":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("CustomFields", CustomFields, reader);
			CustomFields.FromJson(reader);
			break;
		case "Description":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Description"] = reader.ReadString();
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
		case "Phase":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Phase", Phase, reader);
			Phase.FromJson(reader);
			break;
		case "ProjectDetailPages":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ProjectDetailPages", ProjectDetailPages, reader);
			ProjectDetailPages.FromJson(reader);
			break;
		case "SubmitDescription":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SubmitDescription"] = reader.ReadString();
			break;
		case "WorkflowStatusPage":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("WorkflowStatusPage", WorkflowStatusPage, reader);
			WorkflowStatusPage.FromJson(reader);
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
}
