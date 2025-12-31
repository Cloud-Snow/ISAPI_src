using System;
using System.Collections;
using System.Security.Permissions;
using System.Web;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Used to add, delete, and arrange the menu items that are displayed in a Web Part menu. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public class MenuItemCollection : CollectionBase
{
	/// <summary>Gets the MenuItem at the specified indexed location in the collection.</summary>
	/// <returns>Microsoft.SharePoint.WebPartPages.MenuItem. The MenuItem object at the specified index location.</returns>
	/// <param name="index">The indexed location of the MenuItem object in the collection.</param>
	public MenuItem this[int index] => (MenuItem)base.List[index];

	internal MenuItemCollection()
	{
	}

	/// <summary>Adds a previously created MenuItem to the end of the current menu.</summary>
	/// <param name="menuItem">A MenuItem object that represents the menu item to add to the current menu.</param>
	public void Add(MenuItem menuItem)
	{
		base.List.Add(menuItem);
	}

	/// <summary>Adds an array of previously created MenuItem objects to the collection.</summary>
	/// <param name="menuItemsToAdd">An array of MenuItem objects to be added to the end of the current collection.</param>
	public void AddRange(MenuItem[] menuItemsToAdd)
	{
		if (menuItemsToAdd == null)
		{
			throw new ArgumentNullException();
		}
		foreach (MenuItem value in menuItemsToAdd)
		{
			base.List.Add(value);
		}
	}

	/// <summary>Determines if the specified MenuItem is a member of the collection.</summary>
	/// <returns>true if the MenuItem object is found in the collection; otherwise, false.</returns>
	/// <param name="menuItem">The MenuItem object that you are searching for in the collection.</param>
	public bool Contains(MenuItem menuItem)
	{
		return base.List.Contains(menuItem);
	}

	/// <summary>Retrieves the first index of a specific item in the collection. </summary>
	/// <returns>Int32 value that represents the first index location of the specified MenuItem object.</returns>
	/// <param name="menuItem">The MenuItem object that you want to locate within a collection.</param>
	public int IndexOf(MenuItem menuItem)
	{
		return base.List.IndexOf(menuItem);
	}

	/// <summary>Deletes the first instance of the specified MenuItem from the collection.</summary>
	/// <param name="menuItem">A MenuItem object that is to be removed.</param>
	public void Remove(MenuItem menuItem)
	{
		base.List.Remove(menuItem);
	}

	/// <summary>Replaces the first instance of the first MenuItem parameter with the second MenuItem parameter.</summary>
	/// <param name="oldMenuItem">The MenuItem object that you want to delete from the collection.</param>
	/// <param name="newMenuItem">The MenuItem object that you want to add to the collection.</param>
	public void Replace(MenuItem oldMenuItem, MenuItem newMenuItem)
	{
		int num = IndexOf(oldMenuItem);
		if (num != -1)
		{
			Insert(num, newMenuItem);
			base.List.Remove(oldMenuItem);
		}
		else
		{
			Add(newMenuItem);
		}
	}

	/// <summary>Returns a MenuItem in a collection, and all subcollections with an ID matching the parameter.</summary>
	/// <returns>A MenuItem object with the specified ID. Returns null if a MenuItem does not exist.</returns>
	/// <param name="menuItemID">The unique identifier of the menu item.</param>
	public MenuItem ItemFromID(string menuItemID)
	{
		foreach (MenuItem item in base.List)
		{
			if (item.MenuID == menuItemID)
			{
				return item;
			}
			if (item.IsParent)
			{
				MenuItem menuItem2 = item.MenuItems.ItemFromID(menuItemID);
				if (menuItem2 != null)
				{
					return menuItem2;
				}
			}
		}
		return null;
	}

	/// <summary>Copies the entire collection into a one-dimensional array starting at the specified index. </summary>
	/// <param name="array">An array of MenuItem objects to be added to the menu.</param>
	/// <param name="index">The location in the current collection to add the array of MenuItem objects.</param>
	public void CopyTo(MenuItem[] array, int index)
	{
		base.InnerList.CopyTo(0, array, index, base.InnerList.Count);
	}

	/// <summary>Returns an enumerator that can iterate through the collection. </summary>
	/// <returns>A System.Collections.IEnumerator that you can use to iterate through the collection.</returns>
	public new IEnumerator GetEnumerator()
	{
		return base.GetEnumerator();
	}

	/// <summary>Adds a previously created MenuItem at the specified index within the menu item collection.</summary>
	/// <param name="index">The location in the collection to add the menu item.</param>
	/// <param name="value">The MenuItem object to add to the collection.</param>
	public void Insert(int index, MenuItem value)
	{
		base.InnerList.Insert(index, value);
	}
}
