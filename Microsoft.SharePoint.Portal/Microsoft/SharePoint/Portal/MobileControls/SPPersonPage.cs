using System;
using System.Security.Permissions;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.MobileControls;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SPPersonPage : SPMobilePage
{
	private string m_webTitle;

	public string WebTitle => m_webTitle;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		UserProfile pageProfile = ProfilePropertyLoader.GetPageProfile(Page);
		if (pageProfile != null)
		{
			m_webTitle = (string)pageProfile["PreferredName"].Value;
			base.ActiveForm.Title = SPHttpUtility.HtmlEncode(m_webTitle);
		}
	}
}
