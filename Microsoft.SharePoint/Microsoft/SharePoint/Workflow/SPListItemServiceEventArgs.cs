using System;
using System.Collections;
using System.Security.Permissions;
using System.Workflow.Activities;
using System.Workflow.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Workflow;

/// <summary>Represents the event parameters of an event involving a SharePoint item.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPListItemServiceEventArgs : ExternalDataEventArgs
{
	public Guid id;

	/// <summary>The ID of the list on which the item resides.</summary>
	public Guid listId;

	/// <summary>The ID of the item.</summary>
	public int itemId;

	public string executor;

	/// <summary>A hash table containing the properties of the item before the event occurred.</summary>
	public Hashtable beforeProperties;

	/// <summary>A hash table containing the properties of the item after the event occurred.</summary>
	public Hashtable afterProperties;

	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	internal SPListItemServiceEventArgs(Guid id, Guid listId, int itemId, string executor, Hashtable beforeProperties, Hashtable afterProperties)
		: base(Guid.Empty, null, null)
	{
		this.id = id;
		this.listId = listId;
		this.itemId = itemId;
		this.executor = executor;
		this.beforeProperties = beforeProperties;
		this.afterProperties = afterProperties;
	}

	internal SPListItemServiceEventArgs(Guid workflowId, IPendingWork workHandler, object workItem)
		: base(workflowId, workHandler, workItem)
	{
	}
}
