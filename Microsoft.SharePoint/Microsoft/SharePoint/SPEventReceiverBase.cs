using System;
using System.ComponentModel;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Base class that provides methods for event receivers in the Windows SharePoint Services object model. This class is never instantiated.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPEventReceiverBase
{
	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	[EditorBrowsable(EditorBrowsableState.Never)]
	[Obsolete("Use EventFiringEnabled")]
	protected bool EventFiringDisabled => SPEventManager.EventFiringDisabled;

	protected bool EventFiringEnabled
	{
		get
		{
			return !SPEventManager.EventFiringDisabled;
		}
		set
		{
			SPEventManager.EventFiringDisabled = !value;
		}
	}

	/// <summary>Enables events to be raised.</summary>
	[EditorBrowsable(EditorBrowsableState.Never)]
	[Obsolete("Use EventFiringEnabled")]
	protected void EnableEventFiring()
	{
		SPEventManager.EventFiringDisabled = false;
	}

	/// <summary>Prevents events from being raised.</summary>
	[EditorBrowsable(EditorBrowsableState.Never)]
	[Obsolete("Use EventFiringEnabled")]
	protected void DisableEventFiring()
	{
		SPEventManager.EventFiringDisabled = true;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPEventReceiverBase" /> class.</summary>
	public SPEventReceiverBase()
	{
	}
}
