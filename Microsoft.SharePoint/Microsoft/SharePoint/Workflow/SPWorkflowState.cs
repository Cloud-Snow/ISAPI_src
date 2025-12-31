using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.Workflow;

/// <summary>Provides workflow state values to specify for a workflow filter, either as inclusive or exclusive filter criteria. </summary>
[Flags]
[SubsetCallableType]
public enum SPWorkflowState
{
	/// <summary>Include or exclude no workflows or workflow tasks from the collection.</summary>
	None = 0,
	/// <summary>Include or exclude all locked workflows or workflow tasks from the collection.</summary>
	Locked = 1,
	/// <summary>Include or exclude all workflows or workflow tasks that are currently running from the collection.</summary>
	Running = 2,
	/// <summary>Include or exclude all completed workflows or workflow tasks from the collection.</summary>
	Completed = 4,
	/// <summary>Include or exclude all cancelled workflows or workflow tasks from the collection.</summary>
	Cancelled = 8,
	/// <summary>Include or exclude all workflows or workflow tasks that are currently expiring from the collection.</summary>
	Expiring = 0x10,
	/// <summary>Include or exclude all expired workflows or workflow tasks from the collection.</summary>
	Expired = 0x20,
	/// <summary>Include or exclude all workflows or workflow tasks that are currently faulting from the collection.</summary>
	Faulting = 0x40,
	/// <summary>Include or exclude all workflows or workflow tasks that have been terminated from the collection.</summary>
	Terminated = 0x80,
	/// <summary>Include or exclude all workflows or workflow tasks that have been suspended from the collection.</summary>
	Suspended = 0x100,
	/// <summary>Include or exclude all workflows or workflow tasks that have been orphaned from the collection.</summary>
	Orphaned = 0x200,
	/// <summary>Include or exclude all workflows or workflow tasks that have new workflow events from the collection.</summary>
	HasNewEvents = 0x400,
	/// <summary>Include or exclude all workflows or workflow tasks that have not yet started from the collection.</summary>
	NotStarted = 0x800,
	/// <summary>Include or exclude all workflows or workflow tasks from the collection.</summary>
	All = 0xFFF
}
