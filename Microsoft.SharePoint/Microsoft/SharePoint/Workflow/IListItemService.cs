using System;
using System.Collections;
using System.Security.Permissions;
using System.Workflow.Activities;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Workflow;

/// <summary>Represents an ExternalDataExchangeService interface that enables workflow activities to request actions and handle events concerning SharePoint list items, outside the workflow instance itself.</summary>
[CorrelationParameter("id")]
[CorrelationParameter("itemId")]
[CorrelationParameter("listId")]
[ExternalDataExchange]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IListItemService
{
	/// <summary>Raised when the item is created.</summary>
	[CorrelationAlias("id", "e.id")]
	[CorrelationAlias("itemId", "e.itemId")]
	[CorrelationAlias("listId", "e.listId")]
	event EventHandler<SPListItemServiceEventArgs> OnItemCreated;

	/// <summary>Raised when the item is changed.</summary>
	[CorrelationAlias("id", "e.id")]
	[CorrelationAlias("itemId", "e.itemId")]
	[CorrelationAlias("listId", "e.listId")]
	event EventHandler<SPListItemServiceEventArgs> OnItemChanged;

	/// <summary>Raised when the item is deleted.</summary>
	[CorrelationAlias("id", "e.id")]
	[CorrelationAlias("itemId", "e.itemId")]
	[CorrelationAlias("listId", "e.listId")]
	event EventHandler<SPListItemServiceEventArgs> OnItemDeleted;

	/// <summary>Raised when the item is checked in.</summary>
	[CorrelationAlias("id", "e.id")]
	[CorrelationAlias("itemId", "e.itemId")]
	[CorrelationAlias("listId", "e.listId")]
	event EventHandler<SPListItemServiceEventArgs> OnItemCheckedIn;

	/// <summary>Raised when the item is checked out.</summary>
	[CorrelationAlias("id", "e.id")]
	[CorrelationAlias("itemId", "e.itemId")]
	[CorrelationAlias("listId", "e.listId")]
	event EventHandler<SPListItemServiceEventArgs> OnItemCheckedOut;

	/// <summary>Raised when the item check out is undone.</summary>
	[CorrelationAlias("id", "e.id")]
	[CorrelationAlias("itemId", "e.itemId")]
	[CorrelationAlias("listId", "e.listId")]
	event EventHandler<SPListItemServiceEventArgs> OnItemUncheckedOut;

	/// <summary>Raised when an attachment is added to the item.</summary>
	[CorrelationAlias("id", "e.id")]
	[CorrelationAlias("itemId", "e.itemId")]
	[CorrelationAlias("listId", "e.listId")]
	event EventHandler<SPListItemServiceEventArgs> OnItemAttachmentAdded;

	/// <summary>Raised when an attachment is deleted from the item.</summary>
	[CorrelationAlias("id", "e.id")]
	[CorrelationAlias("itemId", "e.itemId")]
	[CorrelationAlias("listId", "e.listId")]
	event EventHandler<SPListItemServiceEventArgs> OnItemAttachmentDeleted;

	/// <summary>Raised when the item is moved from the list on which it resided.</summary>
	[CorrelationAlias("id", "e.id")]
	[CorrelationAlias("itemId", "e.itemId")]
	[CorrelationAlias("listId", "e.listId")]
	event EventHandler<SPListItemServiceEventArgs> OnItemFileMoved;

	/// <summary>Creates a new list item on the specified list.</summary>
	/// <param name="id">Reserved for internal use.</param>
	/// <param name="listId">The ID of the list on which to create the item.  </param>
	/// <param name="itemId">The ID of the item. </param>
	/// <param name="itemProperties">A hash table containing the item properties for the item. </param>
	[CorrelationInitializer]
	int CreateListItem(Guid id, Guid listId, int itemId, Hashtable itemProperties);

	/// <summary>Create a new document on the specified list.</summary>
	/// <param name="id">Reserved for internal use.</param>
	/// <param name="listId">The ID of the list on which to create the document. </param>
	/// <param name="itemId">The item ID of the document. </param>
	/// <param name="itemProperties">A hash table containing the item properties for the document. </param>
	/// <param name="fileContents">The contents of the new document. </param>
	[CorrelationInitializer]
	int CreateDocument(Guid id, Guid listId, int itemId, Hashtable itemProperties, byte[] fileContents);

	/// <summary>Copies the specified list item to the specified list.</summary>
	/// <param name="id">Reserved for internal use.</param>
	/// <param name="listId">The ID of the list on which the item currently resides.  </param>
	/// <param name="itemId">The ID of the item. </param>
	/// <param name="toList">The ID of the list to which to copy the item. </param>
	/// <param name="overwrite">True to overwrite the item is it already exists on the target list. </param>
	[CorrelationInitializer]
	void CopyListItem(Guid id, Guid listId, int itemId, Guid toList, bool overwrite);

	/// <summary>Updates the specified list item.</summary>
	/// <param name="id">Reserved for internal use.</param>
	/// <param name="listId">The ID of the list on which the list resides.  </param>
	/// <param name="itemId">The ID of the item. </param>
	/// <param name="itemProperties">A hash table containing the updated item properties for the item.   </param>
	[CorrelationInitializer]
	void UpdateListItem(Guid id, Guid listId, int itemId, Hashtable itemProperties);

	/// <summary>Updates the specified document.</summary>
	/// <param name="id">Reserved for internal use.</param>
	/// <param name="listId">The ID of the list on which the document resides. </param>
	/// <param name="itemId">The item ID of the document.</param>
	/// <param name="itemProperties">A hash table containing the updated item properties for the document.  </param>
	/// <param name="overwriteFromTemplate"></param>
	/// <param name="fileContents">The updated contents of the document. </param>
	[CorrelationInitializer]
	void UpdateDocument(Guid id, Guid listId, int itemId, Hashtable itemProperties, bool overwriteFromTemplate, byte[] fileContents);

	/// <summary>Deletes the specified list item.</summary>
	/// <param name="id">Reserved for internal use.</param>
	/// <param name="listId">The ID of the list on which the item resides. </param>
	/// <param name="itemId">The ID of the item to delete.</param>
	[CorrelationInitializer]
	void DeleteListItem(Guid id, Guid listId, int itemId);

	/// <summary>Checks out the specified list item.</summary>
	/// <param name="id">Reserved for internal use.</param>
	/// <param name="listId">The ID of the list on which the item resides.  </param>
	/// <param name="itemId">The ID of the item.  </param>
	[CorrelationInitializer]
	void CheckOutListItem(Guid id, Guid listId, int itemId);

	/// <summary>Checks in the specified SharePoint list item.</summary>
	/// <param name="id">Reserved for internal use. </param>
	/// <param name="listId">The ID of the list on which the item resides. </param>
	/// <param name="itemId">The ID of the item. </param>
	/// <param name="comment">Any comment to accompany the item check in.</param>
	[CorrelationInitializer]
	void CheckInListItem(Guid id, Guid listId, int itemId, string comment);

	/// <summary>Undoes the check out of the specified list item.</summary>
	/// <param name="id">Reserved for internal use.</param>
	/// <param name="listId">The ID of the list on which the item resides. </param>
	/// <param name="itemId">The ID of the item.</param>
	[CorrelationInitializer]
	void UndoCheckOutListItem(Guid id, Guid listId, int itemId);

	/// <summary>Initializes the specified list item for events raised by the IListItemService interface.</summary>
	/// <param name="id">The ID to use for events raised on the specified list item. </param>
	/// <param name="listId">The ID of the list on which the item is located. </param>
	/// <param name="itemId">The ID of the item to initialize </param>
	[CorrelationInitializer]
	void InitializeForEvent(Guid id, Guid listId, int itemId);
}
