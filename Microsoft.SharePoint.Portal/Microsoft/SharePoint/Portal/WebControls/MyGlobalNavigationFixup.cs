using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class MyGlobalNavigationFixup : SPControl
{
	private class HiddenRibbonStyle : Style
	{
		protected override void FillStyleAttributes(CssStyleCollection attributes, IUrlResolutionService urlResolver)
		{
			base.FillStyleAttributes(attributes, urlResolver);
			attributes["visibility"] = "hidden";
			attributes["height"] = "0px";
			attributes["min-height"] = "0px";
		}
	}

	private void HideMasterPageControl(string strID)
	{
		Control control = Page.Master.FindControl(strID);
		if (control != null)
		{
			control.Visible = false;
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (base.DesignMode)
		{
			return;
		}
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		if (contextWeb.CurrentUser != null && contextWeb.CurrentUser.IsSiteAdmin)
		{
			HideMasterPageControl("RibbonTabRowRight");
			return;
		}
		bool flag = false;
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current != null)
		{
			flag = current.HasAvailableTabs;
		}
		if (flag)
		{
			HideMasterPageControl("RibbonTabRowRight");
			HideMasterPageControl("SiteActionsMenuMain");
		}
		else
		{
			current.Visible = false;
			HiddenRibbonStyle style = new HiddenRibbonStyle();
			Page.Header.StyleSheet.CreateStyleRule(style, this, "body #s4-ribbonrow");
		}
	}

	public MyGlobalNavigationFixup()
	{
	}
}
