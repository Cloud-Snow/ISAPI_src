using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>A template that defines the menu items for a specific menu.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class HtmlMenuItemCollection : CollectionBase
{
	/// <summary>Initializes a new instance of the HtmlMenuItemCollection class.</summary>
	public HtmlMenuItemCollection()
	{
	}

	/// <summary>Adds a menu item to a menu.</summary>
	/// <returns>A 32-bit signed integer that represents the index of the menu item added to the collection.</returns>
	/// <param name="objItem">Object that contains the menu item that is added to the menu.</param>
	public int Add(HtmlMenuItem objItem)
	{
		return base.List.Add(objItem);
	}

	/// <summary>Determines whether this collection contains a specified menu item.</summary>
	/// <returns>true if this collection contains a specified menu item; otherwise, false.</returns>
	/// <param name="objItem">Object that contains the menu item.</param>
	public bool Contains(HtmlMenuItem objItem)
	{
		return base.List.Contains(objItem);
	}

	/// <summary>Gets the index of the menu item.</summary>
	/// <returns>A 32-bit signed integer that represents the index of the menu item.</returns>
	/// <param name="objItem">Object that contains the menu item.</param>
	public int IndexOf(HtmlMenuItem objItem)
	{
		return base.List.IndexOf(objItem);
	}

	/// <summary>Inserts a menu item at the specified location.</summary>
	/// <param name="index">The location where the specified menu item is to be inserted. </param>
	/// <param name="objItem">The object that contains the menu item to be inserted.</param>
	public void Insert(int index, HtmlMenuItem objItem)
	{
		base.List.Insert(index, objItem);
	}

	/// <summary>Removes a menu item from a menu.</summary>
	/// <param name="objItem">The object that contains the menu item to be removed.</param>
	public void Remove(HtmlMenuItem objItem)
	{
		base.List.Remove(objItem);
	}
}
