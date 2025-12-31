using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>A template that defines a menu.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ParseChildren(true, "MenuItems")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class HtmlMenu : WebControl
{
	private HtmlMenuItemCollection m_HtmlMenuItemCollection;

	/// <summary>Gets the HtmlMenuItemCollection object that is associated with this menu.</summary>
	/// <returns>The Microsoft.SharePoint.Portal.WebControls.HtmlMenuItemCollection object that is associated with this menu.</returns>
	public HtmlMenuItemCollection MenuItems => m_HtmlMenuItemCollection;

	/// <summary>Initializes a new instance of the HtmlMenu class.</summary>
	public HtmlMenu()
	{
		m_HtmlMenuItemCollection = new HtmlMenuItemCollection();
	}

	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		CssRegistration.Register("Themable/portal.css");
		if (SearchCommon.IsIE5Plus(HttpContext.Current.Request.Browser) || SearchCommon.IsSafari(HttpContext.Current.Request.Browser) || SearchCommon.IsChrome(HttpContext.Current.Request.Browser))
		{
			ScriptLink.Register(Page, "HtmlMenus.js", localizable: false);
			ScriptLink.Register(Page, "owsbrows.js", SPUtility.ContextCompatibilityLevel < 15);
		}
	}

	/// <param name="output"></param>
	protected override void Render(HtmlTextWriter output)
	{
		if ((!SearchCommon.IsIE5Plus(HttpContext.Current.Request.Browser) && !SearchCommon.IsSafari(HttpContext.Current.Request.Browser) && !SearchCommon.IsChrome(HttpContext.Current.Request.Browser)) || m_HtmlMenuItemCollection.Count == 0)
		{
			return;
		}
		output.AddStyleAttribute("display", "none");
		output.AddAttribute("id", HttpEncodingUtility.HtmlAttributeEncode(ClientID), fEndode: false);
		output.AddAttribute("CLASS", "ms-MenuUIPopupBody");
		output.RenderBeginTag(HtmlTextWriterTag.Div);
		output.AddAttribute("CLASS", "ms-MenuUI");
		output.AddAttribute("CELLPADDING", "0");
		output.AddAttribute("CELLSPACING", "0");
		output.RenderBeginTag(HtmlTextWriterTag.Table);
		output.RenderBeginTag("TBody");
		foreach (HtmlMenuItem item in m_HtmlMenuItemCollection)
		{
			item.RenderControl(output);
		}
		output.RenderEndTag();
		output.RenderEndTag();
		output.RenderEndTag();
	}
}
