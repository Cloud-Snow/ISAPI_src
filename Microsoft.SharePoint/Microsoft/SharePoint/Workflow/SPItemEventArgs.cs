using System;
using System.Collections;
using System.Security.Permissions;
using System.Workflow.Activities;
using System.Workflow.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Workflow;

/// <summary>Represents the event parameters of an event involving the item on which a workflow instance is running.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPItemEventArgs : ExternalDataEventArgs
{
	/// <summary>The ID of the workflow instance.</summary>
	public Guid workflowId;

	/// <summary>A hash table of the item properties before the event.</summary>
	public Hashtable beforeProperties;

	/// <summary>A hash table of the item properties after the event.</summary>
	public Hashtable afterProperties;

	internal SPItemEventArgs(Guid workflowId, Hashtable beforeProperties, Hashtable afterProperties)
		: base(workflowId, null, null)
	{
		this.workflowId = workflowId;
		this.beforeProperties = beforeProperties;
		this.afterProperties = afterProperties;
	}

	internal SPItemEventArgs(Guid workflowId, IPendingWork workHandler, object workItem)
		: base(workflowId, workHandler, workItem)
	{
	}
}
