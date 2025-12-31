using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Base class that provides a default implementation for the <see cref="M:Microsoft.SharePoint.Upgrade.SPManager.StopEvent" /> handler.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class StopEventReceiver
{
	private bool m_fStopped;

	/// <summary>Gets or sets a Boolean value that specifies whether the upgrade is stopped.</summary>
	/// <returns>true if the upgrade is stopped; otherwise, false.</returns>
	protected bool Stopped
	{
		get
		{
			return m_fStopped;
		}
		set
		{
			m_fStopped = value;
		}
	}

	internal void StopEventHandlerMethod(object sender, EventArgs args)
	{
		m_fStopped = true;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Upgrade.StopEventReceiver" /> class.</summary>
	public StopEventReceiver()
	{
	}
}
