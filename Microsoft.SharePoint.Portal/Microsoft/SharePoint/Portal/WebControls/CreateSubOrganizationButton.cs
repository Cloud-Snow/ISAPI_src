using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class CreateSubOrganizationButton : SPLinkButton
{
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		ProfilePropertyLoader profilePropertyLoader = ProfilePropertyLoader.FindLoader(Page);
		if (profilePropertyLoader != null && profilePropertyLoader.Type == ProfileType.Organization)
		{
			base.Text = StringResourceManager.GetString(LocStringId.OrganizationProfileManage_CreateSubProfile_Text);
			base.NavigateUrl = UserProfileGlobal.GetMySitePortalLayoutsUrl(SPServiceContext.Current, profilePropertyLoader.ProfileAdminCreatePageWithRedirect);
		}
	}

	public CreateSubOrganizationButton()
	{
	}
}
