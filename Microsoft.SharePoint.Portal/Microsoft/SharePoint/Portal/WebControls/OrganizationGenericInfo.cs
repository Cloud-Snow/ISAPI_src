using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This class is no longer supported.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class OrganizationGenericInfo : WebControl
{
	public OrganizationGenericInfo()
	{
	}

	protected override void Render(HtmlTextWriter output)
	{
		ProfilePropertyLoader profilePropertyLoader = ProfilePropertyLoader.FindLoader(Page);
		if (profilePropertyLoader == null || profilePropertyLoader.LoadedProfile == null || profilePropertyLoader.LoadedProfile.ProfileType != ProfileType.Organization)
		{
			SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.MyPage_PageTitle_Error_Text), output);
			return;
		}
		OrganizationProfile organizationProfile = (OrganizationProfile)profilePropertyLoader.LoadedProfile;
		SPHttpUtility.HtmlEncode(organizationProfile.ProfileSubtype.Name, output);
		output.Write("<br>");
		SPHttpUtility.HtmlEncode(organizationProfile.MembersCount.ToString(), output);
		output.Write(" ");
		SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.OrganizationProfileViewer_GenericInfo_MemberCount_Text), output);
	}
}
