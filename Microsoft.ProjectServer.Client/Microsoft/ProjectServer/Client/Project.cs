using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Contains the common properties for draft projects and published projects.</summary>
[ScriptType("PS.Project", ServerTypeId = "{533000bc-b31e-43a1-abd9-d5e7710cc641}")]
public class Project : ClientObject
{
	/// <summary>Gets the approved end date in the project portfolio planner.</summary>
	[Remote]
	public DateTime ApprovedEnd
	{
		get
		{
			CheckUninitializedProperty("ApprovedEnd");
			return (DateTime)base.ObjectData.Properties["ApprovedEnd"];
		}
	}

	/// <summary>Gets the approved start date in the project portfolio planner.</summary>
	[Remote]
	public DateTime ApprovedStart
	{
		get
		{
			CheckUninitializedProperty("ApprovedStart");
			return (DateTime)base.ObjectData.Properties["ApprovedStart"];
		}
	}

	[Remote]
	public bool CalculateActualCosts
	{
		get
		{
			CheckUninitializedProperty("CalculateActualCosts");
			return (bool)base.ObjectData.Properties["CalculateActualCosts"];
		}
	}

	[Remote]
	public bool CalculatesActualCosts
	{
		get
		{
			CheckUninitializedProperty("CalculatesActualCosts");
			return (bool)base.ObjectData.Properties["CalculatesActualCosts"];
		}
	}

	/// <summary>Gets the enterprise resource who has the project checked out.</summary>
	[Remote]
	public User CheckedOutBy
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("CheckedOutBy", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "CheckedOutBy"));
				base.ObjectData.ClientObjectProperties["CheckedOutBy"] = user;
			}
			return user;
		}
	}

	/// <summary>Gets the date the project was checked out.</summary>
	[Remote]
	public DateTime CheckedOutDate
	{
		get
		{
			CheckUninitializedProperty("CheckedOutDate");
			return (DateTime)base.ObjectData.Properties["CheckedOutDate"];
		}
	}

	/// <summary>Gets the description of the current checkout action for the project.</summary>
	[Remote]
	public string CheckOutDescription
	{
		get
		{
			CheckUninitializedProperty("CheckOutDescription");
			return (string)base.ObjectData.Properties["CheckOutDescription"];
		}
	}

	/// <summary>Gets the session GUID that is associated with the current check out.</summary>
	[Remote]
	public Guid CheckOutId
	{
		get
		{
			CheckUninitializedProperty("CheckOutId");
			return (Guid)base.ObjectData.Properties["CheckOutId"];
		}
	}

	/// <summary>Gets the date the project was created.</summary>
	[Remote]
	public DateTime CreatedDate
	{
		get
		{
			CheckUninitializedProperty("CreatedDate");
			return (DateTime)base.ObjectData.Properties["CreatedDate"];
		}
	}

	[Remote]
	public int CriticalSlackLimit
	{
		get
		{
			CheckUninitializedProperty("CriticalSlackLimit");
			return (int)base.ObjectData.Properties["CriticalSlackLimit"];
		}
	}

	/// <summary>Gets the collection of custom fields that have values set for the project.</summary>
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

	[Remote]
	public DateTime DefaultFinishTime
	{
		get
		{
			CheckUninitializedProperty("DefaultFinishTime");
			return (DateTime)base.ObjectData.Properties["DefaultFinishTime"];
		}
	}

	/// <summary>Gets the time unit for the default overtime rate that is stored by the <see cref="P:Microsoft.ProjectServer.Client.PublishedProject.DefaultOvertimeRate" /> property.</summary>
	[Remote]
	public OvertimeRateFormat DefaultOvertimeRateUnits
	{
		get
		{
			CheckUninitializedProperty("DefaultOvertimeRateUnits");
			return (OvertimeRateFormat)base.ObjectData.Properties["DefaultOvertimeRateUnits"];
		}
	}

	/// <summary>Gets the time unit for the default overtime rate that is stored by the <see cref="P:Microsoft.ProjectServer.Client.PublishedProject.DefaultStandardRate" /> property.</summary>
	[Remote]
	public StandardRateFormat DefaultStandardRateUnits
	{
		get
		{
			CheckUninitializedProperty("DefaultStandardRateUnits");
			return (StandardRateFormat)base.ObjectData.Properties["DefaultStandardRateUnits"];
		}
	}

	[Remote]
	public DateTime DefaultStartTime
	{
		get
		{
			CheckUninitializedProperty("DefaultStartTime");
			return (DateTime)base.ObjectData.Properties["DefaultStartTime"];
		}
	}

	/// <summary>Gets the enterprise project type (EPT) for the project.</summary>
	[Remote]
	public EnterpriseProjectType EnterpriseProjectType
	{
		get
		{
			EnterpriseProjectType enterpriseProjectType;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("EnterpriseProjectType", out var value))
			{
				enterpriseProjectType = (EnterpriseProjectType)value;
			}
			else
			{
				enterpriseProjectType = new EnterpriseProjectType(base.Context, new ObjectPathProperty(base.Context, base.Path, "EnterpriseProjectType"));
				base.ObjectData.ClientObjectProperties["EnterpriseProjectType"] = enterpriseProjectType;
			}
			return enterpriseProjectType;
		}
	}

	[Remote]
	public bool HasMppPendingImport
	{
		get
		{
			CheckUninitializedProperty("HasMppPendingImport");
			return (bool)base.ObjectData.Properties["HasMppPendingImport"];
		}
	}

	[Remote]
	public bool HonorConstraints
	{
		get
		{
			CheckUninitializedProperty("HonorConstraints");
			return (bool)base.ObjectData.Properties["HonorConstraints"];
		}
	}

	/// <summary>Gets the GUID of the project.</summary>
	[Remote]
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	/// <summary>True if the project is checked out; otherwise, false.</summary>
	[Remote]
	public bool IsCheckedOut
	{
		get
		{
			CheckUninitializedProperty("IsCheckedOut");
			return (bool)base.ObjectData.Properties["IsCheckedOut"];
		}
	}

	/// <summary>Gets the most recent date the project was published.</summary>
	[Remote]
	public DateTime LastPublishedDate
	{
		get
		{
			CheckUninitializedProperty("LastPublishedDate");
			return (DateTime)base.ObjectData.Properties["LastPublishedDate"];
		}
	}

	/// <summary>Gets the most recent date the project was saved.</summary>
	[Remote]
	public DateTime LastSavedDate
	{
		get
		{
			CheckUninitializedProperty("LastSavedDate");
			return (DateTime)base.ObjectData.Properties["LastSavedDate"];
		}
	}

	[Remote]
	public bool MoveActualIfLater
	{
		get
		{
			CheckUninitializedProperty("MoveActualIfLater");
			return (bool)base.ObjectData.Properties["MoveActualIfLater"];
		}
	}

	[Remote]
	public bool MoveActualToStatus
	{
		get
		{
			CheckUninitializedProperty("MoveActualToStatus");
			return (bool)base.ObjectData.Properties["MoveActualToStatus"];
		}
	}

	[Remote]
	public bool MoveRemainingIfEarlier
	{
		get
		{
			CheckUninitializedProperty("MoveRemainingIfEarlier");
			return (bool)base.ObjectData.Properties["MoveRemainingIfEarlier"];
		}
	}

	[Remote]
	public bool MoveRemainingToStatus
	{
		get
		{
			CheckUninitializedProperty("MoveRemainingToStatus");
			return (bool)base.ObjectData.Properties["MoveRemainingToStatus"];
		}
	}

	[Remote]
	public bool MultipleCriticalPaths
	{
		get
		{
			CheckUninitializedProperty("MultipleCriticalPaths");
			return (bool)base.ObjectData.Properties["MultipleCriticalPaths"];
		}
	}

	/// <summary>Gets the result of the Optimizer in a project portfolio analysis.</summary>
	[Remote]
	public CommittedDecisionResult OptimizerDecision
	{
		get
		{
			CheckUninitializedProperty("OptimizerDecision");
			return (CommittedDecisionResult)base.ObjectData.Properties["OptimizerDecision"];
		}
	}

	/// <summary>Gets the percent complete of the project summary task.</summary>
	[Remote]
	public int PercentComplete
	{
		get
		{
			CheckUninitializedProperty("PercentComplete");
			return (int)base.ObjectData.Properties["PercentComplete"];
		}
	}

	/// <summary>Gets the current workflow phase of the project.</summary>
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
	}

	/// <summary>Gets the result of the Planner in a project portfolio analysis.</summary>
	[Remote]
	public CommittedDecisionResult PlannerDecision
	{
		get
		{
			CheckUninitializedProperty("PlannerDecision");
			return (CommittedDecisionResult)base.ObjectData.Properties["PlannerDecision"];
		}
	}

	[Remote]
	public string ProjectSiteUrl
	{
		get
		{
			CheckUninitializedProperty("ProjectSiteUrl");
			return (string)base.ObjectData.Properties["ProjectSiteUrl"];
		}
	}

	[Remote]
	public ProjectSummaryTask ProjectSummaryTask
	{
		get
		{
			ProjectSummaryTask projectSummaryTask;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ProjectSummaryTask", out var value))
			{
				projectSummaryTask = (ProjectSummaryTask)value;
			}
			else
			{
				projectSummaryTask = new ProjectSummaryTask(base.Context, new ObjectPathProperty(base.Context, base.Path, "ProjectSummaryTask"));
				base.ObjectData.ClientObjectProperties["ProjectSummaryTask"] = projectSummaryTask;
			}
			return projectSummaryTask;
		}
	}

	/// <summary>Gets the type of project (standard project, template, master project, or subproject).</summary>
	[Remote]
	public ProjectType ProjectType
	{
		get
		{
			CheckUninitializedProperty("ProjectType");
			return (ProjectType)base.ObjectData.Properties["ProjectType"];
		}
	}

	/// <summary>Gets the collection of Project Server Queue Service jobs that are associated with the project.</summary>
	[Remote]
	public QueueJobCollection QueueJobs
	{
		get
		{
			QueueJobCollection queueJobCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("QueueJobs", out var value))
			{
				queueJobCollection = (QueueJobCollection)value;
			}
			else
			{
				queueJobCollection = new QueueJobCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "QueueJobs"));
				base.ObjectData.ClientObjectProperties["QueueJobs"] = queueJobCollection;
			}
			return queueJobCollection;
		}
	}

	[Remote]
	public bool ScheduledFromStart
	{
		get
		{
			CheckUninitializedProperty("ScheduledFromStart");
			return (bool)base.ObjectData.Properties["ScheduledFromStart"];
		}
	}

	[Remote]
	public bool SplitInProgress
	{
		get
		{
			CheckUninitializedProperty("SplitInProgress");
			return (bool)base.ObjectData.Properties["SplitInProgress"];
		}
	}

	[Remote]
	public bool SpreadActualCostsToStatus
	{
		get
		{
			CheckUninitializedProperty("SpreadActualCostsToStatus");
			return (bool)base.ObjectData.Properties["SpreadActualCostsToStatus"];
		}
	}

	[Remote]
	public bool SpreadPercentCompleteToStatus
	{
		get
		{
			CheckUninitializedProperty("SpreadPercentCompleteToStatus");
			return (bool)base.ObjectData.Properties["SpreadPercentCompleteToStatus"];
		}
	}

	/// <summary>Gets the current workflow stage of the project.</summary>
	[Remote]
	public Stage Stage
	{
		get
		{
			Stage stage;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Stage", out var value))
			{
				stage = (Stage)value;
			}
			else
			{
				stage = new Stage(base.Context, new ObjectPathProperty(base.Context, base.Path, "Stage"));
				base.ObjectData.ClientObjectProperties["Stage"] = stage;
			}
			return stage;
		}
	}

	[Remote]
	public Guid SummaryTaskId
	{
		get
		{
			CheckUninitializedProperty("SummaryTaskId");
			return (Guid)base.ObjectData.Properties["SummaryTaskId"];
		}
	}

	[Remote]
	public Guid TaskListId
	{
		get
		{
			CheckUninitializedProperty("TaskListId");
			return (Guid)base.ObjectData.Properties["TaskListId"];
		}
	}

	/// <summary>Creates an instance of the Project class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public Project(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ApprovedEnd":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ApprovedEnd"] = reader.ReadDateTime();
			break;
		case "ApprovedStart":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ApprovedStart"] = reader.ReadDateTime();
			break;
		case "CalculateActualCosts":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CalculateActualCosts"] = reader.ReadBoolean();
			break;
		case "CalculatesActualCosts":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CalculatesActualCosts"] = reader.ReadBoolean();
			break;
		case "CheckedOutBy":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("CheckedOutBy", CheckedOutBy, reader);
			CheckedOutBy.FromJson(reader);
			break;
		case "CheckedOutDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CheckedOutDate"] = reader.ReadDateTime();
			break;
		case "CheckOutDescription":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CheckOutDescription"] = reader.ReadString();
			break;
		case "CheckOutId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CheckOutId"] = reader.ReadGuid();
			break;
		case "CreatedDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CreatedDate"] = reader.ReadDateTime();
			break;
		case "CriticalSlackLimit":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CriticalSlackLimit"] = reader.ReadInt32();
			break;
		case "CustomFields":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("CustomFields", CustomFields, reader);
			CustomFields.FromJson(reader);
			break;
		case "DefaultFinishTime":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultFinishTime"] = reader.ReadDateTime();
			break;
		case "DefaultOvertimeRateUnits":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultOvertimeRateUnits"] = reader.ReadEnum<OvertimeRateFormat>();
			break;
		case "DefaultStandardRateUnits":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultStandardRateUnits"] = reader.ReadEnum<StandardRateFormat>();
			break;
		case "DefaultStartTime":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultStartTime"] = reader.ReadDateTime();
			break;
		case "EnterpriseProjectType":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("EnterpriseProjectType", EnterpriseProjectType, reader);
			EnterpriseProjectType.FromJson(reader);
			break;
		case "HasMppPendingImport":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HasMppPendingImport"] = reader.ReadBoolean();
			break;
		case "HonorConstraints":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HonorConstraints"] = reader.ReadBoolean();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "IsCheckedOut":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsCheckedOut"] = reader.ReadBoolean();
			break;
		case "LastPublishedDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LastPublishedDate"] = reader.ReadDateTime();
			break;
		case "LastSavedDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LastSavedDate"] = reader.ReadDateTime();
			break;
		case "MoveActualIfLater":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MoveActualIfLater"] = reader.ReadBoolean();
			break;
		case "MoveActualToStatus":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MoveActualToStatus"] = reader.ReadBoolean();
			break;
		case "MoveRemainingIfEarlier":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MoveRemainingIfEarlier"] = reader.ReadBoolean();
			break;
		case "MoveRemainingToStatus":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MoveRemainingToStatus"] = reader.ReadBoolean();
			break;
		case "MultipleCriticalPaths":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MultipleCriticalPaths"] = reader.ReadBoolean();
			break;
		case "OptimizerDecision":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OptimizerDecision"] = reader.ReadEnum<CommittedDecisionResult>();
			break;
		case "PercentComplete":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PercentComplete"] = reader.ReadInt32();
			break;
		case "Phase":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Phase", Phase, reader);
			Phase.FromJson(reader);
			break;
		case "PlannerDecision":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PlannerDecision"] = reader.ReadEnum<CommittedDecisionResult>();
			break;
		case "ProjectSiteUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ProjectSiteUrl"] = reader.ReadString();
			break;
		case "ProjectSummaryTask":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ProjectSummaryTask", ProjectSummaryTask, reader);
			ProjectSummaryTask.FromJson(reader);
			break;
		case "ProjectType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ProjectType"] = reader.ReadEnum<ProjectType>();
			break;
		case "QueueJobs":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("QueueJobs", QueueJobs, reader);
			QueueJobs.FromJson(reader);
			break;
		case "ScheduledFromStart":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ScheduledFromStart"] = reader.ReadBoolean();
			break;
		case "SplitInProgress":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SplitInProgress"] = reader.ReadBoolean();
			break;
		case "SpreadActualCostsToStatus":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SpreadActualCostsToStatus"] = reader.ReadBoolean();
			break;
		case "SpreadPercentCompleteToStatus":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SpreadPercentCompleteToStatus"] = reader.ReadBoolean();
			break;
		case "Stage":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Stage", Stage, reader);
			Stage.FromJson(reader);
			break;
		case "SummaryTaskId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SummaryTaskId"] = reader.ReadGuid();
			break;
		case "TaskListId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TaskListId"] = reader.ReadGuid();
			break;
		}
		return flag;
	}

	/// <summary>Updates the Project Server Status column in the idea list with a status message.</summary>
	/// <param name="status">The project status message.</param>
	[Remote]
	public void UpdateIdeaListItemStatus(string status)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UpdateIdeaListItemStatus", new object[1] { status });
		context.AddQuery(query);
	}

	/// <summary>Updates the status of a workflow stage for the project.</summary>
	/// <param name="stage">The workflow stage to be updated.</param>
	/// <param name="statusInformation">The status message.</param>
	/// <param name="stageStatusValue">An enumeration constant that indicates the stage status.</param>
	/// <param name="append">True if the status message is appended to the current stage status; false if the status message overwrites the current status.</param>
	[Remote]
	public void UpdateProjectStageStatus(Stage stage, string statusInformation, UpdateProjectStageStatusFieldValue stageStatusValue, bool append)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UpdateProjectStageStatus", new object[4] { stage, statusInformation, stageStatusValue, append });
		context.AddQuery(query);
	}

	/// <summary>Switches the project to the specified stage in a Project Server workflow.</summary>
	/// <param name="stage">The workflow stage.</param>
	[Remote]
	public void EnterProjectStage(Stage stage)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "EnterProjectStage", new object[1] { stage });
		context.AddQuery(query);
	}

	[Remote]
	public void LeaveProjectStage()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "LeaveProjectStage", null);
		context.AddQuery(query);
	}

	/// <summary>Checks whether the current workflow stage requirements are met and the project is ready to move to the next stage.</summary>
	/// <returns>A collection of enumeration constants that describe which of the requirements are not met.</returns>
	[Remote]
	public ClientResult<ReadyToLeaveProjectStageValue> ReadyToLeaveProjectStage()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ReadyToLeaveProjectStage", null);
		context.AddQuery(clientAction);
		ClientResult<ReadyToLeaveProjectStageValue> clientResult = new ClientResult<ReadyToLeaveProjectStageValue>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ResourcePlan GetResourcePlan(DateTime start, DateTime end, TimeScale timeScale)
	{
		ClientRuntimeContext context = base.Context;
		return new ResourcePlan(context, new ObjectPathMethod(context, base.Path, "GetResourcePlan", new object[3] { start, end, timeScale }));
	}
}
