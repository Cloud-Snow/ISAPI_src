using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Represents the menu for a Web Part. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public class Menu
{
	private MenuItemCollection _menuItems;

	internal string MenuID;

	private bool _isWebPartPageDefaultMenu;

	/// <summary>Gets a value indicating the collection of MenuItem objects associated with the menu.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebPartPages.MenuItemCollection" />value that specifies the MenuItem objects for the menu.</returns>
	public MenuItemCollection MenuItems
	{
		get
		{
			if (_menuItems == null)
			{
				_menuItems = new MenuItemCollection();
			}
			return _menuItems;
		}
	}

	/// <summary>Gets a value indicating whether this menu contains any menu items. This property is read-only. </summary>
	/// <returns>true if there are menu items; otherwise, false.</returns>
	public bool IsParent
	{
		get
		{
			if (_menuItems != null)
			{
				return _menuItems.Count > 0;
			}
			return false;
		}
	}

	internal bool IsWebPartPageDefaultMenu
	{
		get
		{
			return _isWebPartPageDefaultMenu;
		}
		set
		{
			_isWebPartPageDefaultMenu = value;
		}
	}

	internal void RenderAsPopup(HtmlTextWriter output, System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		HtcMenu.RenderPopupBeginTag(output, isSubMenu: false, MenuID);
		if (_menuItems != null)
		{
			foreach (MenuItem menuItem in _menuItems)
			{
				menuItem.RenderAsPopup(output, webPart);
			}
		}
		HtcMenu.RenderPopupEndTag(output, isSubMenu: false);
	}

	internal void RenderAsNavigation(HtmlTextWriter output, System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		SPMenu.RenderNavigationBeginTag(output);
		if (_menuItems != null)
		{
			foreach (MenuItem menuItem in _menuItems)
			{
				menuItem.RenderAsNavigation(output, webPart);
			}
		}
		SPMenu.RenderNavigationEndTag(output);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.Menu" /> class.</summary>
	public Menu()
	{
	}
}
