using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Used to create and modify the behavior of items on a Web Part menu. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public class MenuItem
{
	private MenuItemCollection _menuItems;

	private bool _enabled = true;

	private bool _visible = true;

	private bool _checked;

	private string _caption = string.Empty;

	private bool _beginSection;

	private string _menuID = string.Empty;

	private string _popupText = string.Empty;

	private string _clientEvent = string.Empty;

	private System.Web.UI.WebControls.WebParts.WebPart _webPart;

	internal string ConfirmText = string.Empty;

	private string _icon = string.Empty;

	internal bool NeedsEncoding = true;

	private EventHandler _onClick;

	private WebPartEventHandler _webPartVerbServerEvent;

	internal string ClientServerEventText
	{
		get
		{
			string empty = string.Empty;
			if (OnClick != null || WebPartVerbServerEvent != null)
			{
				string text = ClientEvent;
				string text2 = string.Empty;
				if (_webPart != null && WebPartManager.GetCurrentWebPartManager(_webPart.Page) is SPWebPartManager sPWebPartManager)
				{
					string text3 = ((_webPart.Zone != null) ? WSSProps.GetStorageKeyAsString(_webPart, sPWebPartManager?.AttachedProperties) : _webPart.UniqueID);
					text2 = _webPart.Page.ClientScript.GetPostBackEventReference(sPWebPartManager, text3 + ";" + MenuID);
				}
				if (text != string.Empty && text[text.Length - 1] != ';')
				{
					text += ";";
				}
				empty = text + text2;
			}
			else
			{
				empty = ClientEvent;
			}
			if (ConfirmText != string.Empty)
			{
				string text4 = (NeedsEncoding ? SPHttpUtility.EcmaScriptStringLiteralEncode(ConfirmText) : ConfirmText);
				empty = "if(confirm('" + text4 + "')) {" + empty + "}";
			}
			return empty;
		}
	}

	internal string PopupText
	{
		get
		{
			return _popupText;
		}
		set
		{
			NeedsEncoding = true;
			_popupText = value;
		}
	}

	/// <summary>Gets or sets whether the menu item is enabled. </summary>
	/// <returns>true if the menu item is enabled; otherwise, false. The default is true.</returns>
	public bool Enabled
	{
		get
		{
			return _enabled;
		}
		set
		{
			_enabled = value;
		}
	}

	/// <summary>Gets or sets whether a menu item is displayed. </summary>
	/// <returns>true if the menu item is visible on the menu; otherwise, false. The default is true.</returns>
	public bool Visible
	{
		get
		{
			return _visible;
		}
		set
		{
			_visible = value;
		}
	}

	/// <summary>Gets or sets whether to visually display a check mark next to the menu item. </summary>
	/// <returns>true to display a check mark next to the menu item; otherwise, false. The default is false.</returns>
	public bool Checked
	{
		get
		{
			return _checked;
		}
		set
		{
			_checked = value;
		}
	}

	/// <summary>Gets or sets the text caption that is displayed for the menu item. </summary>
	/// <returns>A string that represents the text caption of the menu item.</returns>
	public string Caption
	{
		get
		{
			return _caption;
		}
		set
		{
			NeedsEncoding = true;
			_caption = value;
		}
	}

	/// <summary>Gets or sets whether to create or delete a separator line above a menu item. </summary>
	/// <returns>true if a separator is to be displayed above the menu item; otherwise, false. The default is false.</returns>
	public bool BeginSection
	{
		get
		{
			return _beginSection;
		}
		set
		{
			_beginSection = value;
		}
	}

	/// <summary>Gets or sets the unique identifier for a Web Part menu item. Token replacement is allowed. </summary>
	/// <returns>The unique identifier for a menu item.</returns>
	public string MenuID
	{
		get
		{
			return _menuID;
		}
		set
		{
			NeedsEncoding = true;
			_menuID = value;
		}
	}

	/// <summary>Gets or sets the client-side Microsoft JScript code to execute when this menu item is clicked. </summary>
	/// <returns>A string which specifies the JScript code for the click event which needs to get sent to the client.</returns>
	public string ClientEvent
	{
		get
		{
			return _clientEvent;
		}
		set
		{
			NeedsEncoding = true;
			_clientEvent = value;
		}
	}

	/// <summary>Gets or sets the server-side function to execute for server-side menu items. </summary>
	/// <returns>Specifies the System.EventHandler when a menu item is clicked.</returns>
	public EventHandler OnClick
	{
		get
		{
			return _onClick;
		}
		set
		{
			NeedsEncoding = true;
			_onClick = value;
		}
	}

	internal WebPartEventHandler WebPartVerbServerEvent
	{
		get
		{
			return _webPartVerbServerEvent;
		}
		set
		{
			NeedsEncoding = true;
			_webPartVerbServerEvent = value;
		}
	}

	/// <summary>Gets the collection of MenuItem objects for a submenu.</summary>
	/// <returns>A Microsoft.SharePoint.WebPartPages.MenuItemCollection object representing all of the MenuItem objects of a menu's submenu.</returns>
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

	/// <summary>Gets whether the menu item contains child menu items. </summary>
	/// <returns>true if the menu item contains child menu items; false if the menu is a standalone menu item.</returns>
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

	internal string Icon
	{
		get
		{
			return _icon;
		}
		set
		{
			NeedsEncoding = true;
			_icon = value;
		}
	}

	internal MenuItem()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.MenuItem" /> class.</summary>
	/// <param name="displayText">Text to display for this menu item.</param>
	/// <param name="clientEvent">The client event script to run when this menu item is clicked.</param>
	public MenuItem(string displayText, string clientEvent)
	{
		Caption = displayText;
		ClientEvent = clientEvent;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.MenuItem" /> class.</summary>
	/// <param name="displayText">Text to display for this menu item.</param>
	/// <param name="clientEvent">The client event script to run when this menu item is clicked.</param>
	/// <param name="menuID">The menu ID to assign to this menu item.</param>
	public MenuItem(string displayText, string clientEvent, string menuID)
		: this(displayText, clientEvent)
	{
		MenuID = menuID;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.MenuItem" /> class.</summary>
	/// <param name="displayText">Text to display for this menu item.</param>
	/// <param name="menuID">The menu ID to assign this menu item.</param>
	/// <param name="onClick">The server event handler to run when this menu item is clicked.</param>
	public MenuItem(string displayText, string menuID, EventHandler onClick)
	{
		Caption = displayText;
		OnClick = onClick;
		MenuID = menuID;
	}

	internal void Click(object sender, EventArgs e)
	{
		if (OnClick != null)
		{
			OnClick(sender, e);
		}
		else if (WebPartVerbServerEvent != null)
		{
			WebPartVerbServerEvent(sender, e as WebPartEventArgs);
		}
	}

	internal void RenderAsPopup(HtmlTextWriter output, System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		_webPart = webPart;
		if (BeginSection)
		{
			HtcMenuSeparator.RenderAsPopupStatic(output);
		}
		if (!_enabled)
		{
			output.AddAttribute(HtmlTextWriterAttribute.Disabled, "true", fEncode: false);
		}
		if (!_visible)
		{
			output.AddAttribute(HtmlTextWriterAttribute.Style, "display:none", fEncode: false);
		}
		if (_checked)
		{
			output.AddAttribute("checked", "true", fEndode: false);
		}
		if (_popupText.Length != 0)
		{
			output.AddAttribute(HtmlTextWriterAttribute.Title, NeedsEncoding ? SPHttpUtility.HtmlEncode(_popupText) : _popupText, fEncode: false);
		}
		if (MenuID.Length > 0)
		{
			output.AddAttribute(HtmlTextWriterAttribute.Id, NeedsEncoding ? SPHttpUtility.HtmlEncode(MenuID) : MenuID, fEncode: false);
		}
		if (_icon.Length > 0)
		{
			output.AddAttribute("iconsrc", NeedsEncoding ? SPHttpUtility.HtmlUrlAttributeEncode(_icon) : _icon, fEndode: false);
		}
		if (IsParent)
		{
			HtcSubMenu.RenderPopupBeginTag(output, Caption);
			foreach (MenuItem menuItem in _menuItems)
			{
				menuItem.RenderAsPopup(output, webPart);
			}
			HtcSubMenu.RenderPopupEndTag(output);
		}
		else
		{
			output.AddAttribute("onmenuclick", NeedsEncoding ? SPHttpUtility.HtmlEncode(ClientServerEventText) : ClientServerEventText, fEndode: false);
			HtcMenuOption.RenderAsPopup(output, Caption);
		}
	}

	internal void RenderAsNavigation(HtmlTextWriter output, System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		_webPart = webPart;
		if (BeginSection)
		{
			output.Write("<hr/>");
		}
		if (!_enabled)
		{
			output.AddAttribute(HtmlTextWriterAttribute.Disabled, "true", fEncode: false);
		}
		if (!_visible)
		{
			output.AddAttribute(HtmlTextWriterAttribute.Style, "display:none", fEncode: false);
		}
		if (_checked)
		{
			output.AddAttribute("checked", "true", fEndode: false);
		}
		if (_popupText.Length != 0)
		{
			output.AddAttribute(HtmlTextWriterAttribute.Title, NeedsEncoding ? SPHttpUtility.HtmlEncode(_popupText) : _popupText, fEncode: false);
		}
		string onClickText = (IsParent ? string.Empty : (NeedsEncoding ? SPHttpUtility.HtmlEncode(ClientServerEventText) : ClientServerEventText));
		SPMenuOption.RenderAsNavigation(NeedsEncoding ? SPHttpUtility.HtmlEncode(Caption) : Caption, null, onClickText, MenuID, output, needsEncoding: false);
		if (!IsParent)
		{
			return;
		}
		SPMenu.RenderNavigationBeginTag(output);
		output.Write("<ul style='margin-top:0;margin-bottom:0'>");
		foreach (MenuItem menuItem in _menuItems)
		{
			menuItem.RenderAsNavigation(output, webPart);
		}
		output.Write("</ul>");
		SPMenu.RenderNavigationEndTag(output);
	}
}
