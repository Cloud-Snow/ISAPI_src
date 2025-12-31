using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Workflow;

/// <summary>An event receiver that is used to capture events that occur to specific workflow library items.</summary>
[Obsolete("SPWorkflowLibraryEventReceiver is a deprecated class.")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPWorkflowLibraryEventReceiver : SPItemEventReceiver
{
	/// <summary>Initializes a new instance of the <see cref="SPWorkflowLibraryEventReceiver" /> class.</summary>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public SPWorkflowLibraryEventReceiver()
	{
	}

	/// <summary>Event that is raised when a new workflow item is created.</summary>
	/// <param name="properties">An SPItemEventProperties object that contains information about an item event.</param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public override void ItemAdded(SPItemEventProperties properties)
	{
	}

	/// <summary>Event that is raised when a workflow item is modified.</summary>
	/// <param name="properties">An SPItemEventProperties object that contains information about an item event.</param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public override void ItemUpdated(SPItemEventProperties properties)
	{
	}

	/// <summary>Event that is raised when a file is moved.</summary>
	/// <param name="properties">An SPItemEventProperties object that contains information about an item event.</param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public override void ItemFileMoved(SPItemEventProperties properties)
	{
	}
}
