using System;
using System.Security.Permissions;
using System.Workflow.Activities;
using System.Workflow.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Workflow;

/// <summary>Represents the event parameters of a workflow instance being initiated.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPActivationEventArgs : ExternalDataEventArgs
{
	/// <summary>The ID of the new workflow instance.</summary>
	public Guid workflowId;

	/// <summary>The initial properties of the workflow as it starts, such as the user who initiated the workflow, and the list and item on which the workflow was initiated.</summary>
	public SPWorkflowActivationProperties properties;

	internal SPActivationEventArgs(Guid workflowId, SPWorkflowActivationProperties properties)
		: base(workflowId, null, null)
	{
		this.workflowId = workflowId;
		this.properties = properties;
	}

	internal SPActivationEventArgs(Guid workflowId, IPendingWork workHandler, object workItem)
		: base(workflowId, workHandler, workItem)
	{
	}
}
