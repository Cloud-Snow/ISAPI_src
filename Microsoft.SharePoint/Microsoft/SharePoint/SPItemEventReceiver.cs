using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Provides methods for trapping events that occur to items. This class is never instantiated.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPItemEventReceiver : SPEventReceiverBase
{
	private void BaseItemEventReceiver(SPItemEventProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		properties.Status = SPEventReceiverStatus.Continue;
	}

	/// <summary>Synchronous Before event that occurs when a new item is added to its containing object.</summary>
	/// <param name="properties"></param>
	public virtual void ItemAdding(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Synchronous Before event that occurs when an existing item is changed, for example, when the user changes data in one or more fields.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPItemEventProperties" /> object that represents properties of the event handler.</param>
	public virtual void ItemUpdating(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Synchronous Before event that occurs before an existing item is completely deleted.</summary>
	/// <param name="properties"></param>
	public virtual void ItemDeleting(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Synchronous Before event that occurs as a file is being checked in.</summary>
	/// <param name="properties"></param>
	public virtual void ItemCheckingIn(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Synchronous Before event that occurs after an item is checked out.</summary>
	/// <param name="properties"></param>
	public virtual void ItemCheckingOut(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Synchronous Before event that occurs when an item is being unchecked out.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPItemEventProperties" /> object that represents properties of the event handler.</param>
	public virtual void ItemUncheckingOut(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Synchronous Before event that occurs when a user adds an attachment to an item.</summary>
	/// <param name="properties"></param>
	public virtual void ItemAttachmentAdding(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Synchronous Before event that occurs when a user removes an attachment from an item.</summary>
	/// <param name="properties"></param>
	public virtual void ItemAttachmentDeleting(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Occurs when a file is being moved.</summary>
	/// <param name="properties"></param>
	public virtual void ItemFileMoving(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	public virtual void ItemVersionDeleting(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Asynchronous After event that occurs after a new item has been added to its containing object.</summary>
	/// <param name="properties"></param>
	public virtual void ItemAdded(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Asynchronous After event that occurs after an existing item is changed, for example, when the user changes data in one or more fields.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPItemEventProperties" /> object that represents properties of the event handler.</param>
	public virtual void ItemUpdated(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Asynchronous After event that occurs after an existing item is completely deleted.</summary>
	/// <param name="properties"></param>
	public virtual void ItemDeleted(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Asynchronous After event that occurs after an item is checked in.</summary>
	/// <param name="properties"></param>
	public virtual void ItemCheckedIn(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Asynchronous After event that occurs after an item is checked out.</summary>
	/// <param name="properties"></param>
	public virtual void ItemCheckedOut(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Synchronous Before event that occurs when an item is being unchecked out.</summary>
	/// <param name="properties"></param>
	public virtual void ItemUncheckedOut(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Asynchronous After event that occurs after a user adds an attachment to an item.</summary>
	/// <param name="properties"></param>
	public virtual void ItemAttachmentAdded(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Asynchronous After event that occurs when after a user removes an attachment from an item.</summary>
	/// <param name="properties"></param>
	public virtual void ItemAttachmentDeleted(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Occurs after a file is moved.</summary>
	/// <param name="properties"></param>
	public virtual void ItemFileMoved(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	public virtual void ItemFileConverted(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	public virtual void ItemVersionDeleted(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <param name="properties"></param>
	public virtual void ContextEvent(SPItemEventProperties properties)
	{
		BaseItemEventReceiver(properties);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPItemEventReceiver" /> class.</summary>
	public SPItemEventReceiver()
	{
	}
}
