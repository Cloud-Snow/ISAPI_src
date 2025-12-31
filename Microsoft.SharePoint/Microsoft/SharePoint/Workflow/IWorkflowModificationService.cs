using System;
using System.Security.Permissions;
using System.Workflow.Activities;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Workflow;

/// <summary>Represents an ExternalDataExchangeService interface that enables workflow activities to request a workflow modification be enabled, and to respond when the workflow is modified, outside the workflow instance itself.</summary>
[CorrelationParameter("modificationId")]
[ExternalDataExchange]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IWorkflowModificationService
{
	/// <summary>Raised when a running workflow instance is modified.</summary>
	[CorrelationAlias("modificationId", "e.modificationId")]
	event EventHandler<SPModificationEventArgs> OnWorkflowModified;

	/// <summary>Enables the specified workflow modification.</summary>
	/// <param name="modificationId">The ID of the workflow modification to enable. </param>
	/// <param name="contextData">The context data to pass to the workflow modification. </param>
	[CorrelationInitializer]
	void EnableWorkflowModification(Guid modificationId, string contextData);

	[CorrelationInitializer]
	void EnableWorkflowModificationOfType(Guid modificationId, Guid modificationTypeId, string contextData, string nameFormatData);
}
