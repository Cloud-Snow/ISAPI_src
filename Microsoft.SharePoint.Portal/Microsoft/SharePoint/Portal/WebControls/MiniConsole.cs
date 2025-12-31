using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ParseChildren(ChildrenAsProperties = false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class MiniConsole : SPControl
{
	private bool _ShouldRenderInitialized;

	private bool _ShouldRender;

	private bool ShouldRender
	{
		get
		{
			if (!_ShouldRenderInitialized)
			{
				foreach (Control control3 in Controls)
				{
					if (control3.Visible && !(control3 is LiteralControl))
					{
						if (!(control3 is RepeatedControls))
						{
							_ShouldRender = true;
							break;
						}
						foreach (Control control4 in control3.Controls)
						{
							if (control4.Visible && !(control4 is LiteralControl))
							{
								_ShouldRender = true;
								break;
							}
						}
					}
					if (_ShouldRender)
					{
						break;
					}
				}
				_ShouldRenderInitialized = true;
			}
			return _ShouldRender;
		}
	}

	protected override void RenderChildren(HtmlTextWriter writer)
	{
		if (ShouldRender)
		{
			base.RenderChildren(writer);
		}
	}

	protected override void Render(HtmlTextWriter writer)
	{
		if (!Visible || !HasControls() || !ShouldRender)
		{
			return;
		}
		if (!base.DesignMode)
		{
			if (PageUtility.IsPageCurrentlyInSomeEditMode(Page))
			{
				writer.Write("<div id=\"" + ClientID + "\" class=\"ms-miniconsoleEdit\">");
			}
			else
			{
				writer.Write("<div id=\"" + ClientID + "\" class=\"ms-miniconsole\">");
			}
			writer.Write("<div class=\"ms-wikieditouter\">");
		}
		writer.Write("\r\n                <table  id=\"miniconsole\" cellspacing=\"0\" cellpadding=\"0\" border=\"0\" width=\"100%\"><tr><td>\r\n                    <table class=\"ms-wikieditsecond\" cellspacing=\"0\" cellpadding=\"0\" border=\"0\" width=\"100%\"><tr><td>\r\n                        <table class=\"ms-wikieditthird\" cellspacing=\"0\" cellpadding=\"0\" border=\"0\" width=\"100%\"><tr><td>\r\n                        <!-- this is for the orange cast inside the menu -->\r\n                            <table class=\"ms-wikieditorange\" cellspacing=\"0\" cellpadding=\"0\" border=\"0\" width=\"100%\">\r\n                                <tr>\r\n                                    <td class=\"ms-wikieditorangeinnera\" style=\"width:100%;\">&nbsp;</td>\r\n                                </tr>\r\n                                <tr>\r\n                                    <td>\r\n                                        <table class=\"ms-wikitoolbar\" cellpadding=\"2\" cellspacing=\"0\" border=\"0\" width=\"100%\" >\r\n                                        <tr>\r\n                    ");
		base.Render(writer);
		writer.Write("\r\n                                </tr></table>\r\n                                </td></tr></table>\r\n                            </td></tr></table>\r\n                        </td></tr></table>\r\n                    </td></tr></table>");
		if (!base.DesignMode)
		{
			writer.Write("</div></div>");
		}
	}
}
