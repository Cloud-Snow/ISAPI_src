using System;
using System.Security.Permissions;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.MobileControls;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class MobilePersonalSpaceMainHeading : SPMobileLabel
{
	protected override void OnPreRender(EventArgs e)
	{
		string webTitle = ((SPPersonPage)Page).WebTitle;
		if (webTitle == null)
		{
			base.Text = StringResourceManager.GetString(LocStringId.MyPage_PageTitle_Error_Text);
		}
		else
		{
			base.Text = webTitle;
		}
	}
}
