using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>This type or member supports Microsoft Windows SharePoint Services and is not intended to be used directly from your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class HtcSubMenu : HtcMenuItem
{
	protected HtcMenu _menu = new HtcMenu();

	public HtcMenu ChildMenu
	{
		get
		{
			return _menu;
		}
		set
		{
			_menu = value;
		}
	}

	/// <param name="obj"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void AddParsedSubObject(object obj)
	{
		if (obj is HtcMenuItem newMenuItem)
		{
			_menu.AddChild(newMenuItem);
		}
	}

	/// <param name="output"></param>
	public override void RenderAsPopup(HtmlTextWriter output)
	{
		RenderAsPopup(output, _menu, _iconSrc, _iconAlt, _displayText, _description);
	}

	/// <param name="output"></param>
	/// <param name="menu"></param>
	/// <param name="iconSrc"></param>
	/// <param name="displayText"></param>
	public static void RenderAsPopup(HtmlTextWriter output, HtcMenu menu, string iconSrc, string displayText)
	{
		RenderAsPopup(output, menu, iconSrc, null, displayText, null);
	}

	public static void RenderAsPopup(HtmlTextWriter output, HtcMenu menu, string iconSrc, string iconAlt, string displayText, string description)
	{
		RenderPopupBeginTag(output, iconSrc, iconAlt, displayText, description);
		menu.RenderAsPopup(output, isSubMenu: true);
		RenderPopupEndTag(output);
	}

	/// <param name="output"></param>
	/// <param name="menu"></param>
	/// <param name="iconSrc"></param>
	/// <param name="iconAlt"></param>
	/// <param name="displayText"></param>
	public static void RenderAsPopup(HtmlTextWriter output, HtcMenu menu, string iconSrc, string iconAlt, string displayText)
	{
		RenderAsPopup(output, menu, iconSrc, iconAlt, displayText, null);
	}

	public static void RenderPopupBeginTag(HtmlTextWriter output, string iconSrc, string iconAlt, string displayText, string description)
	{
		if (iconAlt != null && iconAlt.Length > 0)
		{
			output.AddAttribute("iconAltText", iconAlt);
		}
		if (iconSrc != null && iconSrc.Length > 0)
		{
			output.AddAttribute("iconSrc", iconSrc);
		}
		if (description != null && description.Length > 0)
		{
			output.AddAttribute("description", description);
		}
		if (displayText != null && displayText.Length > 0)
		{
			output.AddAttribute("text", displayText);
		}
		output.AddAttribute("type", "submenu", fEndode: false);
		output.RenderBeginTag("ie:menuitem");
		output.AddAttribute("type", "label", fEndode: false);
		output.RenderBeginTag("ie:menuitem");
		output.RenderEndTag();
	}

	/// <param name="output"></param>
	/// <param name="iconSrc"></param>
	/// <param name="iconAlt"></param>
	/// <param name="displayText"></param>
	public static void RenderPopupBeginTag(HtmlTextWriter output, string iconSrc, string iconAlt, string displayText)
	{
		RenderPopupBeginTag(output, iconSrc, iconAlt, displayText, null);
	}

	/// <param name="output"></param>
	/// <param name="displayText"></param>
	public static void RenderPopupBeginTag(HtmlTextWriter output, string displayText)
	{
		RenderPopupBeginTag(output, null, null, displayText, null);
	}

	/// <param name="output"></param>
	public static void RenderPopupEndTag(HtmlTextWriter output)
	{
		output.RenderEndTag();
	}

	public HtcSubMenu()
	{
	}
}
