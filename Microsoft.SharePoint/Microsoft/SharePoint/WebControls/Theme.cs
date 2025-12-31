using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Applies a theme to an .aspx page. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This control applies to SharePoint 2007 theming and is no longer functional", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[ToolboxData("<{0}:Theme runat=\"server\" />")]
public class Theme : SPControl
{
	[Obsolete("This property applies to SharePoint 2007 theming and is no longer functional", false)]
	public string Name => null;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.Theme" /> class.</summary>
	public Theme()
	{
	}
}
