using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Used internally by client-side code. To initialize the client context for development with the Project Server CSOM, use <see cref="T:Microsoft.ProjectServer.Client.ProjectContext" />. </summary>
[ScriptType("PS.ProjectServer", ServerTypeId = "{3a609e5f-e2a1-497c-87a2-e5e8a781c096}")]
public sealed class ProjectServer : ClientObject
{
	[Remote]
	public CalendarCollection Calendars
	{
		get
		{
			CalendarCollection calendarCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Calendars", out var value))
			{
				calendarCollection = (CalendarCollection)value;
			}
			else
			{
				calendarCollection = new CalendarCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Calendars"));
				base.ObjectData.ClientObjectProperties["Calendars"] = calendarCollection;
			}
			return calendarCollection;
		}
	}

	/// <summary>Represents the collection of enterprise custom field definitions in the Project Web App instance.</summary>
	[Remote]
	public CustomFieldCollection CustomFields
	{
		get
		{
			CustomFieldCollection customFieldCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("CustomFields", out var value))
			{
				customFieldCollection = (CustomFieldCollection)value;
			}
			else
			{
				customFieldCollection = new CustomFieldCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "CustomFields"));
				base.ObjectData.ClientObjectProperties["CustomFields"] = customFieldCollection;
			}
			return customFieldCollection;
		}
	}

	/// <summary>Represents the collection of enterprise project types (EPTs) in the Project Web App instance.</summary>
	[Remote]
	public EnterpriseProjectTypeCollection EnterpriseProjectTypes
	{
		get
		{
			EnterpriseProjectTypeCollection enterpriseProjectTypeCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("EnterpriseProjectTypes", out var value))
			{
				enterpriseProjectTypeCollection = (EnterpriseProjectTypeCollection)value;
			}
			else
			{
				enterpriseProjectTypeCollection = new EnterpriseProjectTypeCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "EnterpriseProjectTypes"));
				base.ObjectData.ClientObjectProperties["EnterpriseProjectTypes"] = enterpriseProjectTypeCollection;
			}
			return enterpriseProjectTypeCollection;
		}
	}

	/// <summary>Represents the collection of enterprise resources in a Project Web App instance.</summary>
	[Remote]
	public EnterpriseResourceCollection EnterpriseResources
	{
		get
		{
			EnterpriseResourceCollection enterpriseResourceCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("EnterpriseResources", out var value))
			{
				enterpriseResourceCollection = (EnterpriseResourceCollection)value;
			}
			else
			{
				enterpriseResourceCollection = new EnterpriseResourceCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "EnterpriseResources"));
				base.ObjectData.ClientObjectProperties["EnterpriseResources"] = enterpriseResourceCollection;
			}
			return enterpriseResourceCollection;
		}
	}

	/// <summary>Represents the types of Project Server entities that are exposed through the CSOM.</summary>
	[Remote]
	public EntityTypes EntityTypes
	{
		get
		{
			EntityTypes entityTypes;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("EntityTypes", out var value))
			{
				entityTypes = (EntityTypes)value;
			}
			else
			{
				entityTypes = new EntityTypes(base.Context, new ObjectPathProperty(base.Context, base.Path, "EntityTypes"));
				base.ObjectData.ClientObjectProperties["EntityTypes"] = entityTypes;
			}
			return entityTypes;
		}
	}

	/// <summary>Represents the collection of event handlers that are defined in a Project Web App instance.</summary>
	[Remote]
	public EventHandlerCollection EventHandlers
	{
		get
		{
			EventHandlerCollection eventHandlerCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("EventHandlers", out var value))
			{
				eventHandlerCollection = (EventHandlerCollection)value;
			}
			else
			{
				eventHandlerCollection = new EventHandlerCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "EventHandlers"));
				base.ObjectData.ClientObjectProperties["EventHandlers"] = eventHandlerCollection;
			}
			return eventHandlerCollection;
		}
	}

	/// <summary>Represents the collection of event objects in a Project Web App instance.</summary>
	[Remote]
	public EventCollection Events
	{
		get
		{
			EventCollection eventCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Events", out var value))
			{
				eventCollection = (EventCollection)value;
			}
			else
			{
				eventCollection = new EventCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Events"));
				base.ObjectData.ClientObjectProperties["Events"] = eventCollection;
			}
			return eventCollection;
		}
	}

	[Remote]
	public bool IsDelegate
	{
		get
		{
			CheckUninitializedProperty("IsDelegate");
			return (bool)base.ObjectData.Properties["IsDelegate"];
		}
	}

	[Remote]
	public bool IsReadOnly
	{
		get
		{
			CheckUninitializedProperty("IsReadOnly");
			return (bool)base.ObjectData.Properties["IsReadOnly"];
		}
	}

	/// <summary>Represents the collection of lookup table definitions in the Project Web App instance.</summary>
	[Remote]
	public LookupTableCollection LookupTables
	{
		get
		{
			LookupTableCollection lookupTableCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("LookupTables", out var value))
			{
				lookupTableCollection = (LookupTableCollection)value;
			}
			else
			{
				lookupTableCollection = new LookupTableCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "LookupTables"));
				base.ObjectData.ClientObjectProperties["LookupTables"] = lookupTableCollection;
			}
			return lookupTableCollection;
		}
	}

	/// <summary>Represents the collection of Project Server workflow phases in the Project Web App instance.</summary>
	[Remote]
	public PhaseCollection Phases
	{
		get
		{
			PhaseCollection phaseCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Phases", out var value))
			{
				phaseCollection = (PhaseCollection)value;
			}
			else
			{
				phaseCollection = new PhaseCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Phases"));
				base.ObjectData.ClientObjectProperties["Phases"] = phaseCollection;
			}
			return phaseCollection;
		}
	}

	[Remote]
	public ProjectDetailPageCollection ProjectDetailPages
	{
		get
		{
			ProjectDetailPageCollection projectDetailPageCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ProjectDetailPages", out var value))
			{
				projectDetailPageCollection = (ProjectDetailPageCollection)value;
			}
			else
			{
				projectDetailPageCollection = new ProjectDetailPageCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "ProjectDetailPages"));
				base.ObjectData.ClientObjectProperties["ProjectDetailPages"] = projectDetailPageCollection;
			}
			return projectDetailPageCollection;
		}
	}

	/// <summary>Represents the collection of projects in the Project Web App instance.</summary>
	[Remote]
	public ProjectCollection Projects
	{
		get
		{
			ProjectCollection projectCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Projects", out var value))
			{
				projectCollection = (ProjectCollection)value;
			}
			else
			{
				projectCollection = new ProjectCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Projects"));
				base.ObjectData.ClientObjectProperties["Projects"] = projectCollection;
			}
			return projectCollection;
		}
	}

	/// <summary>Represents the collection of Project Server workflow stages in a Project Web App instance.</summary>
	[Remote]
	public StageCollection Stages
	{
		get
		{
			StageCollection stageCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Stages", out var value))
			{
				stageCollection = (StageCollection)value;
			}
			else
			{
				stageCollection = new StageCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Stages"));
				base.ObjectData.ClientObjectProperties["Stages"] = stageCollection;
			}
			return stageCollection;
		}
	}

	[Remote]
	public TimeSheetPeriodCollection TimeSheetPeriods
	{
		get
		{
			TimeSheetPeriodCollection timeSheetPeriodCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TimeSheetPeriods", out var value))
			{
				timeSheetPeriodCollection = (TimeSheetPeriodCollection)value;
			}
			else
			{
				timeSheetPeriodCollection = new TimeSheetPeriodCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "TimeSheetPeriods"));
				base.ObjectData.ClientObjectProperties["TimeSheetPeriods"] = timeSheetPeriodCollection;
			}
			return timeSheetPeriodCollection;
		}
	}

	/// <summary>Includes methods that Project Server workflows can call at run time.</summary>
	[Remote]
	public WorkflowActivities WorkflowActivities
	{
		get
		{
			WorkflowActivities workflowActivities;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("WorkflowActivities", out var value))
			{
				workflowActivities = (WorkflowActivities)value;
			}
			else
			{
				workflowActivities = new WorkflowActivities(base.Context, new ObjectPathProperty(base.Context, base.Path, "WorkflowActivities"));
				base.ObjectData.ClientObjectProperties["WorkflowActivities"] = workflowActivities;
			}
			return workflowActivities;
		}
	}

	/// <summary>Represents a workflow designer that developers can call at design time.</summary>
	[Remote]
	public WorkflowDesigner WorkflowDesigner
	{
		get
		{
			WorkflowDesigner workflowDesigner;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("WorkflowDesigner", out var value))
			{
				workflowDesigner = (WorkflowDesigner)value;
			}
			else
			{
				workflowDesigner = new WorkflowDesigner(base.Context, new ObjectPathProperty(base.Context, base.Path, "WorkflowDesigner"));
				base.ObjectData.ClientObjectProperties["WorkflowDesigner"] = workflowDesigner;
			}
			return workflowDesigner;
		}
	}

	/// <summary>Initializes a ProjectServer object by using the SharePoint client run-time context.</summary>
	/// <param name="context">The SharePoint client run-time context.</param>
	public ProjectServer(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{3a609e5f-e2a1-497c-87a2-e5e8a781c096}", null))
	{
	}

	/// <summary>Initializes a ProjectServer object by using the SharePoint client run-time context and the Project Web App path.</summary>
	/// <param name="context">The SharePoint client run-time context.</param>
	/// <param name="objectPath">The path of the Project Web App instance.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public ProjectServer(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="peekedName">The name of the property to initialize.</param>
	/// <param name="reader">The JsonReader object that initializes the property value from the JSON data.</param>
	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "Calendars":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Calendars", Calendars, reader);
			Calendars.FromJson(reader);
			break;
		case "CustomFields":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("CustomFields", CustomFields, reader);
			CustomFields.FromJson(reader);
			break;
		case "EnterpriseProjectTypes":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("EnterpriseProjectTypes", EnterpriseProjectTypes, reader);
			EnterpriseProjectTypes.FromJson(reader);
			break;
		case "EnterpriseResources":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("EnterpriseResources", EnterpriseResources, reader);
			EnterpriseResources.FromJson(reader);
			break;
		case "EntityTypes":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("EntityTypes", EntityTypes, reader);
			EntityTypes.FromJson(reader);
			break;
		case "EventHandlers":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("EventHandlers", EventHandlers, reader);
			EventHandlers.FromJson(reader);
			break;
		case "Events":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Events", Events, reader);
			Events.FromJson(reader);
			break;
		case "IsDelegate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsDelegate"] = reader.ReadBoolean();
			break;
		case "IsReadOnly":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsReadOnly"] = reader.ReadBoolean();
			break;
		case "LookupTables":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("LookupTables", LookupTables, reader);
			LookupTables.FromJson(reader);
			break;
		case "Phases":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Phases", Phases, reader);
			Phases.FromJson(reader);
			break;
		case "ProjectDetailPages":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ProjectDetailPages", ProjectDetailPages, reader);
			ProjectDetailPages.FromJson(reader);
			break;
		case "Projects":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Projects", Projects, reader);
			Projects.FromJson(reader);
			break;
		case "Stages":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Stages", Stages, reader);
			Stages.FromJson(reader);
			break;
		case "TimeSheetPeriods":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TimeSheetPeriods", TimeSheetPeriods, reader);
			TimeSheetPeriods.FromJson(reader);
			break;
		case "WorkflowActivities":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("WorkflowActivities", WorkflowActivities, reader);
			WorkflowActivities.FromJson(reader);
			break;
		case "WorkflowDesigner":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("WorkflowDesigner", WorkflowDesigner, reader);
			WorkflowDesigner.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public void StopDelegation()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "StopDelegation", null);
		context.AddQuery(query);
	}

	[Remote]
	public DeletedPublishedAssignmentCollection GetDeletedPublishedAssignments(DateTime deletedDate)
	{
		ClientRuntimeContext context = base.Context;
		return new DeletedPublishedAssignmentCollection(context, new ObjectPathMethod(context, base.Path, "GetDeletedPublishedAssignments", new object[1] { deletedDate }));
	}
}
