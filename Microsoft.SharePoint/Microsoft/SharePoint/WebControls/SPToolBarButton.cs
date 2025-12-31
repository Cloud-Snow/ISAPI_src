using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a SPToolBarButton component.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPToolBarButton : SPLinkButton
{
	/// <summary>Handles the initialization event of an SPToolBarButton object.</summary>
	/// <param name="e">An EventArgs object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		CssClass = "ms-toolbar";
	}

	/// <summary>Sends control content to the specified HtmlTextWriter object, which writes the content to be rendered on the client.</summary>
	/// <param name="output">The HtmlTextWriter object that receives the rendered content.
	/// </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		if (base.ShouldRender)
		{
			output.Write("<table cellpadding='1' cellspacing='0' border='0'><tr><td nowrap='nowrap'>");
			base.Render(output);
			output.Write("</td></tr></table>");
		}
	}

	/// <summary>Initializes a new instance of the SPToolBarButton component.</summary>
	public SPToolBarButton()
	{
	}
}
