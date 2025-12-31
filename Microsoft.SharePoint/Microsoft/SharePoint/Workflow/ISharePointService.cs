using System;
using System.Collections.Specialized;
using System.Security.Permissions;
using System.Workflow.Activities;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Workflow;

/// <summary>Represents an ExternalDataExchangeService interface that enables workflow activities to request actions and handle events outside the workflow instance itself.</summary>
[CorrelationParameter("workflowId")]
[ExternalDataExchange]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ISharePointService
{
	/// <summary>Raised when the workflow instance is first initiated.</summary>
	[CorrelationAlias("workflowId", "e.workflowId")]
	[CorrelationInitializer]
	event EventHandler<SPActivationEventArgs> OnWorkflowActivated;

	/// <summary>Raised when the item on which the workflow instance is running is changed.</summary>
	[CorrelationAlias("workflowId", "e.workflowId")]
	event EventHandler<SPItemEventArgs> OnWorkflowItemChanged;

	/// <summary>Raised when the item on which the workflow instance is running is deleted.</summary>
	[CorrelationAlias("workflowId", "e.workflowId")]
	event EventHandler<SPItemEventArgs> OnWorkflowItemDeleted;

	/// <summary>Writes the specified information to the history list for the workflow.</summary>
	/// <param name="workflowId">The ID of the workflow instance this history list entry concerns. </param>
	/// <param name="eventId">The event type of the history list entry. </param>
	/// <param name="userId">The user ID associated with the history list entry. </param>
	/// <param name="duration">The duration of the workflow event. </param>
	/// <param name="outcome">The outcome of the workflow event. </param>
	/// <param name="description">The description of the workflow event. </param>
	/// <param name="otherData">Any other data to be included in this history list entry. </param>
	void LogToHistoryList(Guid workflowId, SPWorkflowHistoryEventType eventId, int userId, TimeSpan duration, string outcome, string description, string otherData);

	/// <summary>Sets the workflow to the specified workflow status.</summary>
	/// <param name="workflowId">The ID of the workflow instance. </param>
	/// <param name="index"></param>
	/// <param name="state">The status to which to set the workflow. </param>
	void SetState(Guid workflowId, int index, int state);

	/// <summary>Sends an email message concerning the workflow.</summary>
	/// <param name="workflowId">The ID of the workflow instance. </param>
	/// <param name="includeStatus">True to include the workflow status in the email, False not to include the workflow status. </param>
	/// <param name="headers">The headers of the email message. </param>
	/// <param name="body">The body text of the email message </param>
	void SendEmail(Guid workflowId, bool includeStatus, StringDictionary headers, string body);

	/// <summary>Updates all workflow tasks in the specified workflow instance with the specified task properties.</summary>
	/// <param name="workflowId">The ID of the workflow instance. </param>
	/// <param name="properties">The task properties with which to update all tasks in the workflow instance. </param>
	void UpdateAllTasks(Guid workflowId, SPWorkflowTaskProperties properties);

	/// <summary>Initiates the specified workflow instance.</summary>
	/// <param name="workflowId">The ID of the workflow instance to initialize. </param>
	[CorrelationInitializer]
	void InitializeWorkflow(Guid workflowId);
}
