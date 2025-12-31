using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>This type supports Windows SharePoint Services and is not intended to be used directly from your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class HtcMenuOption : HtcMenuItem
{
	protected string _popupText;

	protected string _onClickText;

	public string PopupText
	{
		get
		{
			return _popupText;
		}
		set
		{
			_popupText = value;
		}
	}

	public string OnClickText
	{
		get
		{
			return _onClickText;
		}
		set
		{
			_onClickText = value;
		}
	}

	/// <param name="output"></param>
	public override void RenderAsPopup(HtmlTextWriter output)
	{
		RenderAsPopup(output, _displayText, _description, _popupText, _onClickText, _iconSrc, _iconAlt);
	}

	public static void RenderAsPopup(HtmlTextWriter output, string displayText, string description, string popupText, string onClickText, string iconSrc, string iconAlt)
	{
		if (onClickText != null && onClickText.Length > 0)
		{
			output.AddAttribute("onMenuClick", onClickText);
		}
		if (popupText != null && popupText.Length > 0)
		{
			output.AddAttribute(HtmlTextWriterAttribute.Title, popupText);
		}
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
		RenderPopupBeginTag(output);
		RenderPopupEndTag(output);
	}

	/// <param name="output"></param>
	/// <param name="displayText"></param>
	/// <param name="popupText"></param>
	/// <param name="onClickText"></param>
	/// <param name="iconSrc"></param>
	/// <param name="iconAlt"></param>
	public static void RenderAsPopup(HtmlTextWriter output, string displayText, string popupText, string onClickText, string iconSrc, string iconAlt)
	{
		RenderAsPopup(output, displayText, null, popupText, onClickText, iconSrc, iconAlt);
	}

	/// <param name="output"></param>
	/// <param name="displayText"></param>
	public static void RenderAsPopup(HtmlTextWriter output, string displayText)
	{
		RenderAsPopup(output, displayText, null, null, null, null, null);
	}

	/// <param name="output"></param>
	public static void RenderPopupBeginTag(HtmlTextWriter output)
	{
		output.AddAttribute("type", "option", fEndode: false);
		output.RenderBeginTag("ie:menuitem");
	}

	/// <param name="output"></param>
	public static void RenderPopupEndTag(HtmlTextWriter output)
	{
		output.RenderEndTag();
	}

	public HtcMenuOption()
	{
	}
}
