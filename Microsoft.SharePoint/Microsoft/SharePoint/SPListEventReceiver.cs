using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Provides methods to trap events that occur for lists. This class is never instantiated.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPListEventReceiver : SPEventReceiverBase
{
	private void BaseListEventReceiver(SPListEventProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		properties.Status = SPEventReceiverStatus.Continue;
	}

	/// <summary>Occurs when a field link is being added to a content type.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPListEventProperties" /> object that represents properties of the event handler.</param>
	public virtual void FieldAdding(SPListEventProperties properties)
	{
		BaseListEventReceiver(properties);
	}

	/// <summary>Occurs when a field link is being updated </summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPListEventProperties" /> object that represents properties of the event handler.</param>
	public virtual void FieldUpdating(SPListEventProperties properties)
	{
		BaseListEventReceiver(properties);
	}

	/// <summary>Occurs when a field is in the process of being removed from the list.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPListEventProperties" /> object that represents properties of the event handler.</param>
	public virtual void FieldDeleting(SPListEventProperties properties)
	{
		BaseListEventReceiver(properties);
	}

	/// <param name="properties"></param>
	public virtual void ListAdding(SPListEventProperties properties)
	{
		BaseListEventReceiver(properties);
	}

	/// <param name="properties"></param>
	public virtual void ListDeleting(SPListEventProperties properties)
	{
		BaseListEventReceiver(properties);
	}

	/// <summary>Occurs after a field link is added.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPListEventProperties" /> object that represents properties of the event handler.</param>
	public virtual void FieldAdded(SPListEventProperties properties)
	{
		BaseListEventReceiver(properties);
	}

	/// <summary>Occurs after a field link has been updated </summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPListEventProperties" /> object that represents properties of the event handler.</param>
	public virtual void FieldUpdated(SPListEventProperties properties)
	{
		BaseListEventReceiver(properties);
	}

	/// <summary>Occurs after a field has been removed from the list.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPListEventProperties" /> object that represents properties of the event handler.</param>
	public virtual void FieldDeleted(SPListEventProperties properties)
	{
		BaseListEventReceiver(properties);
	}

	/// <param name="properties"></param>
	public virtual void ListAdded(SPListEventProperties properties)
	{
		BaseListEventReceiver(properties);
	}

	/// <param name="properties"></param>
	public virtual void ListDeleted(SPListEventProperties properties)
	{
		BaseListEventReceiver(properties);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPListEventReceiver" /> class.</summary>
	public SPListEventReceiver()
	{
	}
}
