using System;
using System.Security.Permissions;
using System.Workflow.Activities;
using System.Workflow.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Workflow;

/// <summary>Represents the event parameters of an event involving a workflow modification.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPModificationEventArgs : ExternalDataEventArgs
{
	/// <summary>The ID of the workflow modification.</summary>
	public Guid modificationId;

	/// <summary>The user who modified the workflow.</summary>
	public string user;

	/// <summary>The context data of the workflow modification.</summary>
	public string data;

	internal SPModificationEventArgs(Guid modificationId, string user, string data)
		: base(Guid.Empty, null, null)
	{
		this.modificationId = modificationId;
		this.user = user;
		this.data = data;
	}

	internal SPModificationEventArgs(Guid workflowId, IPendingWork workHandler, object workItem)
		: base(workflowId, workHandler, workItem)
	{
	}
}
