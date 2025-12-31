using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ComVisible(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class TogglableSearchBoxScriptWebPart : SearchBoxScriptWebPart
{
	protected override void OnLoad(EventArgs e)
	{
		base.Visible = !SmallBusinessWebsiteFeature.HideSiteSearchBox;
		base.OnLoad(e);
	}
}
