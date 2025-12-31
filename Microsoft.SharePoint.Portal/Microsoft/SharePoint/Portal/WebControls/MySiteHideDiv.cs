using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class MySiteHideDiv : SPControl
{
	private class HiddenStyle : Style
	{
		protected override void FillStyleAttributes(CssStyleCollection attributes, IUrlResolutionService urlResolver)
		{
			base.FillStyleAttributes(attributes, urlResolver);
			attributes["display"] = "none";
		}
	}

	private bool m_HideRibbonRow;

	private bool m_HideTitleRow;

	public bool HideRibbonRow
	{
		get
		{
			return m_HideRibbonRow;
		}
		set
		{
			m_HideRibbonRow = value;
		}
	}

	public bool HideTitleRow
	{
		get
		{
			return m_HideTitleRow;
		}
		set
		{
			m_HideTitleRow = value;
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		HiddenStyle style = new HiddenStyle();
		SPWebPartManager sPWebPartManager = (SPWebPartManager)WebPartManager.GetCurrentWebPartManager(Page);
		if (sPWebPartManager.DisplayMode != WebPartManager.DesignDisplayMode && sPWebPartManager.DisplayMode != WebPartManager.EditDisplayMode && HideRibbonRow)
		{
			Page.Header.StyleSheet.CreateStyleRule(style, this, "body #mysite-ribbonrow");
		}
		if (HideTitleRow)
		{
			Page.Header.StyleSheet.CreateStyleRule(style, this, "body #mysite-titlerow");
		}
	}
}
