using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ToggleSearchBox : LayoutsPageBase
{
	internal const SPBasePermissions PermissionMask = SPBasePermissions.Open | SPBasePermissions.ViewPages;

	protected CheckBox hideSearchBox;

	protected Button save;

	protected Button cancel;

	protected override bool AllowAnonymousAccess => true;

	protected override SPBasePermissions RightsRequired => SPBasePermissions.Open | SPBasePermissions.ViewPages;

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		hideSearchBox.Checked = SmallBusinessWebsiteFeature.HideSiteSearchBox;
	}

	protected void save_Click(object sender, EventArgs e)
	{
		SmallBusinessWebsiteFeature.HideSiteSearchBox = hideSearchBox.Checked;
		if ("1".Equals(base.Request.QueryString["IsDlg"], StringComparison.Ordinal))
		{
			base.Response.Clear();
			base.Response.Write("<script type=\"text/javascript\">frameElement.commonModalDialogClose(true,null);</script>");
			base.Response.End();
		}
		else
		{
			SPUtility.Redirect(base.Web.ServerRelativeUrl, SPRedirectFlags.Default, Context);
		}
	}
}
