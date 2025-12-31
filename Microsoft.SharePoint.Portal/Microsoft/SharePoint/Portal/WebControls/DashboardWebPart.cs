using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class DashboardWebPart : WebPart
{
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		CssRegistration.Register(CommunitiesConstants.CommunitiesCssFile);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		Controls.Clear();
		CommunityStats child = new CommunityStats();
		Controls.Add(child);
	}

	protected override void RenderWebPart(HtmlTextWriter output)
	{
		EnsureChildControls();
		base.RenderWebPart(output);
	}

	protected override bool RequiresWebPartClientScript()
	{
		return false;
	}
}
