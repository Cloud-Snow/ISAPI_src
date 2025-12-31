using System;
using System.Threading;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Maintains the client-side context for development with a Project Web App instance, and contains the enterprise-wide collections of Project Server objects that exist in Project Web App.</summary>
public class ProjectContext : ClientContext
{
	private const int _queuePollInterval = 2;

	private ProjectServer _server;

	private ServiceStatus _serviceStatus;

	/// <summary>Includes methods that Project Server workflows can call at runtime.</summary>
	public WorkflowActivities WorkflowActivities => _server.WorkflowActivities;

	/// <summary>Represents a workflow designer that developers can call at design time.</summary>
	public WorkflowDesigner WorkflowDesigner => _server.WorkflowDesigner;

	/// <summary>Represents the types of Project Server entities that are exposed through the CSOM.</summary>
	public EntityTypes EntityTypes => _server.EntityTypes;

	/// <summary>Represents the collection of projects in the Project Web App instance.</summary>
	public ProjectCollection Projects => _server.Projects;

	/// <summary>Represents the collection of enterprise custom field definitions in the Project Web App instance.</summary>
	public CustomFieldCollection CustomFields => _server.CustomFields;

	/// <summary>Represents the collection of lookup table definitions in the Project Web App instance.</summary>
	public LookupTableCollection LookupTables => _server.LookupTables;

	/// <summary>Represents the collection of enterprise project types (EPTs) in the Project Web App instance.</summary>
	public EnterpriseProjectTypeCollection EnterpriseProjectTypes => _server.EnterpriseProjectTypes;

	/// <summary>Represents the collection of Project Server workflow phases in the Project Web App instance.</summary>
	public PhaseCollection Phases => _server.Phases;

	/// <summary>Represents the collection of Project Server workflow stages in a Project Web App instance.</summary>
	public StageCollection Stages => _server.Stages;

	public ProjectDetailPageCollection ProjectDetailPages => _server.ProjectDetailPages;

	/// <summary>Represents the collection of enterprise resources in a Project Web App instance.</summary>
	public EnterpriseResourceCollection EnterpriseResources => _server.EnterpriseResources;

	/// <summary>Represents the collection of event objects in a Project Web App instance.</summary>
	public EventCollection Events => _server.Events;

	/// <summary>Represents the collection of event handlers that are defined in a Project Web App instance.</summary>
	public EventHandlerCollection EventHandlers => _server.EventHandlers;

	public TimeSheetPeriodCollection TimeSheetPeriods => _server.TimeSheetPeriods;

	public CalendarCollection Calendars => _server.Calendars;

	public ServiceStatus ServiceStatus => _serviceStatus;

	/// <summary>Creates an instance and initializes a ProjectContext object.</summary>
	/// <param name="url">The path of the Project Web App instance.</param>
	public ProjectContext(string url)
		: base(url)
	{
		_server = new ProjectServer(this);
		_serviceStatus = new ServiceStatus(this, _server);
	}

	public DeletedPublishedAssignmentCollection GetDeletedPublishedAssignments(DateTime deletedDate)
	{
		return _server.GetDeletedPublishedAssignments(deletedDate);
	}

	private static bool IsPendingJob(QueueJob job, out JobState state)
	{
		state = JobState.Unknown;
		if (!job.ServerObjectIsNull.HasValue)
		{
			return true;
		}
		if (job.ServerObjectIsNull == false)
		{
			state = job.JobState;
			switch (state)
			{
			case JobState.Unknown:
			case JobState.ReadyForProcessing:
			case JobState.SendIncomplete:
			case JobState.Processing:
			case JobState.ProcessingDeferred:
			case JobState.OnHold:
			case JobState.Sleeping:
			case JobState.ReadyForLaunch:
				Thread.Sleep(new TimeSpan(0, 0, 2));
				return true;
			}
		}
		state = JobState.Success;
		return false;
	}

	/// <summary>Waits for the specified queue job to complete, or for a maximum number of seconds.</summary>
	/// <returns>The state of the queue job. If the job completes successfully, returns <see cref="F:Microsoft.ProjectServer.Client.JobState.Success" />.</returns>
	/// <param name="timeout">Maximum number of seconds to wait for the queue job to complete.</param>
	public JobState WaitForQueue(QueueJob job, int timeoutSeconds)
	{
		JobState state;
		while (IsPendingJob(job, out state))
		{
			timeoutSeconds -= 2;
			if (timeoutSeconds <= 0)
			{
				break;
			}
			Load(job);
			ExecuteQuery();
		}
		return state;
	}
}
