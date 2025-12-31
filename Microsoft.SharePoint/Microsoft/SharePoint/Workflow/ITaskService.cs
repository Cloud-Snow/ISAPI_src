using System;
using System.Collections.Specialized;
using System.Security.Permissions;
using System.Workflow.Activities;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Workflow;

/// <summary>Represents an ExternalDataExchangeService interface that enables workflow activities to request actions and handle events concerning workflow tasks, outside the workflow instance itself.</summary>
[CorrelationParameter("taskId")]
[ExternalDataExchange]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ITaskService
{
	/// <summary>Raised when the a workflow task is created.</summary>
	[CorrelationAlias("taskId", "e.taskId")]
	event EventHandler<SPTaskServiceEventArgs> OnTaskCreated;

	/// <summary>Raised when the a workflow task is deleted.</summary>
	[CorrelationAlias("taskId", "e.taskId")]
	event EventHandler<SPTaskServiceEventArgs> OnTaskDeleted;

	/// <summary>Raised when the properties of a workflow task are changed.</summary>
	[CorrelationAlias("taskId", "e.taskId")]
	event EventHandler<SPTaskServiceEventArgs> OnTaskChanged;

	/// <summary>Creates a new workflow task.</summary>
	/// <param name="taskId">The ID of the task to create.  </param>
	/// <param name="properties">The properties of the workflow task. </param>
	/// <param name="specialPermissions">Any special permissions for the task created.</param>
	[CorrelationInitializer]
	int CreateTask(Guid taskId, SPWorkflowTaskProperties properties, HybridDictionary specialPermissions);

	/// <summary>Creates a new workflow task of the specified content type.</summary>
	/// <param name="taskId">The ID of the task to create.  </param>
	/// <param name="properties">The properties of the workflow task.  </param>
	/// <param name="taskContentTypeId">The ID of the content type to assign to the workflow task. </param>
	/// <param name="specialPermissions">Any special permissions for the task created.</param>
	[CorrelationInitializer]
	int CreateTaskWithContentType(Guid taskId, SPWorkflowTaskProperties properties, string taskContentTypeId, HybridDictionary specialPermissions);

	/// <summary>Updates a workflow task with the specified properties.</summary>
	/// <param name="taskId">The ID of the workflow task to update.</param>
	/// <param name="properties">The updated properties of the workflow task.  </param>
	void UpdateTask(Guid taskId, SPWorkflowTaskProperties properties);

	/// <summary>Deletes the specified workflow task.</summary>
	/// <param name="taskId">The ID of the workflow task to delete.</param>
	void DeleteTask(Guid taskId);

	/// <summary>Marks the specified workflow task as complete.</summary>
	/// <param name="taskId">The ID of the task to be marked as complete. </param>
	/// <param name="taskOutcome">The outcome of the completed task. </param>
	void CompleteTask(Guid taskId, string taskOutcome);

	/// <summary>Rolls back the specified task.</summary>
	/// <param name="taskId">The ID of the task to roll back.</param>
	/// <param name="reason">The reason the task is to be rolled back.</param>
	void RollbackTask(Guid taskId, string reason);
}
