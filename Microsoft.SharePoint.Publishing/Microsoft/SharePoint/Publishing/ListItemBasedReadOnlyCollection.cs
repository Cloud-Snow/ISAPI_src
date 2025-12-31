using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>The members of this namespace or class are reserved for internal use and are not intended to be used directly from your code.</summary>
/// <typeparam name="T">Type of the items in the collection.</typeparam>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class ListItemBasedReadOnlyCollection<T> : CollectionBase<T> where T : ListItemWrapper
{
	private SPListItemCollection listItemCollection;

	internal SPListItemCollection ListItemCollection => listItemCollection;

	internal ListItemBasedReadOnlyCollection(SPListItemCollection listItemCollection)
		: base((SPBaseCollection)listItemCollection)
	{
		this.listItemCollection = listItemCollection;
	}

	internal override T GetItem(int index)
	{
		ValidateIndex(index);
		return CreateItemInstance(listItemCollection[index]);
	}

	internal virtual void InternalDelete(int index)
	{
		ValidateIndex(index);
		listItemCollection.Delete(index);
		MarkAsModified();
	}

	internal virtual void InternalDeleteById(int id)
	{
		listItemCollection.DeleteItemById(id);
		MarkAsModified();
	}

	/// <summary>Copies the internal collection to the given array starting at the specified index.</summary>
	/// <param name="listItems">Array of listItems to copy the collection data to.</param>
	/// <param name="index">Index of array to start copying the data.</param>
	public void CopyTo(SPListItem[] listItems, int index)
	{
		CopyTo((Array)listItems, index);
	}
}
