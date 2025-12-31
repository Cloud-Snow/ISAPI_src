using System;
using System.Security.Permissions;
using System.Workflow.Activities;
using System.Workflow.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Workflow;

/// <summary>Represents the event parameters of an event involving a workflow task.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPTaskServiceEventArgs : ExternalDataEventArgs
{
	/// <summary>The ID of the workflow task for which the event occurred.</summary>
	public Guid taskId;

	/// <summary>The user that raised the event.</summary>
	public string executor;

	/// <summary>The properties of the workflow task before the event occurred.</summary>
	public SPWorkflowTaskProperties beforeProperties;

	/// <summary>The properties of the workflow task after the event occurred.</summary>
	public SPWorkflowTaskProperties afterProperties;

	internal SPTaskServiceEventArgs(Guid taskId, string executor, SPWorkflowTaskProperties beforeProperties, SPWorkflowTaskProperties afterProperties)
		: base(Guid.Empty, null, null)
	{
		this.taskId = taskId;
		this.executor = executor;
		this.beforeProperties = beforeProperties;
		this.afterProperties = afterProperties;
	}

	internal SPTaskServiceEventArgs(Guid workflowId, IPendingWork workHandler, object workItem)
		: base(workflowId, workHandler, workItem)
	{
	}
}
