using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Provides methods for trapping events that occur to Web sites. This class is never instantiated.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPWebEventReceiver : SPEventReceiverBase
{
	private void BaseWebEventReceiver(SPWebEventProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		properties.Status = SPEventReceiverStatus.Continue;
	}

	/// <summary>Occurs when a site collection is being deleted.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPWebEventProperties" /> object that represents properties of the event handler.</param>
	public virtual void SiteDeleting(SPWebEventProperties properties)
	{
		BaseWebEventReceiver(properties);
	}

	/// <summary>Synchronous Before event that occurs before an existing Web site is completely deleted.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPWebEventProperties" /> object that represents properties of the event handler.</param>
	public virtual void WebDeleting(SPWebEventProperties properties)
	{
		BaseWebEventReceiver(properties);
	}

	/// <summary>Synchronous Before event that occurs before an existing Web site has been renamed or moved to a different parent object.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPWebEventProperties" /> object that represents properties of the event handler.</param>
	public virtual void WebMoving(SPWebEventProperties properties)
	{
		BaseWebEventReceiver(properties);
	}

	/// <param name="properties"></param>
	public virtual void WebAdding(SPWebEventProperties properties)
	{
		BaseWebEventReceiver(properties);
	}

	/// <summary>Occurs after a site collection has been deleted.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPWebEventProperties" /> object that represents properties of the event handler.</param>
	public virtual void SiteDeleted(SPWebEventProperties properties)
	{
		BaseWebEventReceiver(properties);
	}

	/// <summary>Asynchronous After event that occurs after an existing Web site is completely deleted.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPWebEventProperties" /> object that represents properties of the event handler.</param>
	public virtual void WebDeleted(SPWebEventProperties properties)
	{
		BaseWebEventReceiver(properties);
	}

	public virtual void WebRestored(SPWebEventProperties properties)
	{
		BaseWebEventReceiver(properties);
	}

	/// <summary>Asynchronous After event that occurs after an existing Web site has been moved.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPWebEventProperties" /> object that represents properties of the event handler.</param>
	public virtual void WebMoved(SPWebEventProperties properties)
	{
		BaseWebEventReceiver(properties);
	}

	/// <param name="properties"></param>
	public virtual void WebProvisioned(SPWebEventProperties properties)
	{
		BaseWebEventReceiver(properties);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPWebEventReceiver" /> class.</summary>
	public SPWebEventReceiver()
	{
	}
}
