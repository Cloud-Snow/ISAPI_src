using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Represents the collection base class that provides data paging support for large collections and querying support such as sorting and filtering.</summary>
/// <typeparam name="T"></typeparam>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class QueryBasedCollection<T> : CollectionBase<T> where T : class
{
	private Dictionary<int, T> returnedObjects = new Dictionary<int, T>();

	private bool isQueryInUtc;

	private SPQuery internalQuery;

	private SPList internalList;

	/// <summary>Gets the maximum number of items that can be contained in a collection that is using data paging.</summary>
	/// <returns>The maximum number of items that can be contained in a collection that is using data paging.</returns>
	public uint RowLimit
	{
		get
		{
			uint result = 0u;
			if (internalQuery != null)
			{
				result = internalQuery.RowLimit;
			}
			return result;
		}
	}

	internal SPListItemCollection ListItemCollection => base.InternalCollection as SPListItemCollection;

	internal SPList List => internalList;

	/// <summary>Gets an item by its unique identifier (ID).</summary>
	/// <returns>The item matching the unique ID.</returns>
	/// <param name="uniqueId">Unique ID of a list item.</param>
	/// <exception cref="T:System.ArgumentNullException">The <paramref name="UniqueId" /> parameter cannot be null.</exception>
	/// <exception cref="T:System.ArgumentException">The <paramref name="UniqueId" /> is not valid.</exception>
	public T this[Guid uniqueId]
	{
		get
		{
			if (uniqueId.Equals(Guid.Empty))
			{
				throw new ArgumentNullException("uniqueId");
			}
			return EnsureItemIsUnique(ListItemCollection[uniqueId]);
		}
	}

	/// <summary>Gets an item by its Web-relative URL.</summary>
	/// <returns>The item located by the Web-relative URL, or null if the value cannot be found.</returns>
	/// <param name="webRelativeUrl">String that indicates the Web-relative URL of the item.</param>
	/// <exception cref="T:System.ArgumentException">The <paramref name="webRelativeUrl" /> parameter cannot be null or an empty string.</exception>
	/// <exception cref="T:System.ArgumentException">The <paramref name="webRelativeUrl" /> is not valid.</exception>
	public T this[string webRelativeUrl]
	{
		get
		{
			CommonUtilities.ConfirmNotNullOrEmptyString(webRelativeUrl, "webRelativeUrl");
			SPFile file = ListItemCollection.List.Lists.Web.GetFile(webRelativeUrl);
			if (file.Exists)
			{
				return EnsureItemIsUnique(ListItemCollection[file.Item.UniqueId]);
			}
			return null;
		}
	}

	internal bool IsQueryInUtc => isQueryInUtc;

	internal QueryBasedCollection()
	{
	}

	internal QueryBasedCollection(SPList list, SPQuery query)
		: base((SPBaseCollection)list.GetItems(query))
	{
		initialize(list, query);
	}

	/// <summary>Advances the collection to the next subset of paged data.</summary>
	/// <returns>true if a new set of paged data is retrieved; otherwise, false, which means that there is no remaining paged data available.</returns>
	public bool QueryNext()
	{
		bool flag = true;
		if (internalQuery != null)
		{
			internalQuery.ListItemCollectionPosition = (base.InternalCollection as SPListItemCollection).ListItemCollectionPosition;
			flag = null == internalQuery.ListItemCollectionPosition;
			if (!flag)
			{
				base.InternalCollection = internalList.GetItems(internalQuery);
			}
		}
		return !flag;
	}

	/// <summary>Verifies whether the current item has already been retrieved.</summary>
	/// <returns>An object of the specified type.</returns>
	/// <param name="item">The <see cref="T:Microsoft.SharePoint.SPListItem" /> object to be verified.</param>
	protected T EnsureItemIsUnique(SPListItem item)
	{
		if (!returnedObjects.ContainsKey(item.ID))
		{
			T value = CreateItemInstance(item);
			returnedObjects[item.ID] = value;
		}
		return returnedObjects[item.ID];
	}

	internal override T GetItem(int index)
	{
		return EnsureItemIsUnique(ListItemCollection[index]);
	}

	private void initialize(SPList list, SPQuery query)
	{
		internalList = list;
		internalQuery = query;
		if (internalQuery != null)
		{
			isQueryInUtc = internalQuery.DatesInUtc;
		}
		else
		{
			isQueryInUtc = false;
		}
	}
}
