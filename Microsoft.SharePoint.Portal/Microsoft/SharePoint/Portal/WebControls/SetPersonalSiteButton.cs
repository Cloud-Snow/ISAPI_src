using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SetPersonalSiteButton : SPLinkButton
{
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		if (!contextWeb.DoesUserHavePermissions(SPBasePermissions.UseClientIntegration) || !UserProfileGlobal.IsWindowsAuth())
		{
			Visible = false;
		}
		else
		{
			PersonalSpaceActionBar.RegisterActiveXScript(Page, ClientID);
			base.Text = StringResourceManager.GetString(LocStringId.MyPage_SetOfficeSite_Text);
			base.OnClientClick = "setPersonalSite();return false;";
			base.Attributes.Add("style", "display: none;");
		}
		base.OnPreRender(e);
	}
}
