using System;
using System.Security.Permissions;
using System.Text;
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
public sealed class OrganizationList : WebControl
{
	private int m_maxOrganization = 3;

	private OrganizationProfile[] m_organizations;

	public int MaxDisplayOrganization
	{
		get
		{
			return m_maxOrganization;
		}
		set
		{
			m_maxOrganization = value;
		}
	}

	public OrganizationProfile[] Organizations
	{
		get
		{
			if (m_organizations == null)
			{
				ProfilePropertyLoader profilePropertyLoader = ProfilePropertyLoader.FindLoader(Page);
				if (profilePropertyLoader == null || profilePropertyLoader.LoadedProfile == null)
				{
					return null;
				}
				if (profilePropertyLoader.LoadedProfile.ProfileType == ProfileType.User)
				{
					UserProfile userProfile = profilePropertyLoader.LoadedProfile as UserProfile;
					m_organizations = userProfile.GetMyOrganizations();
				}
			}
			return m_organizations;
		}
		set
		{
			m_organizations = value;
		}
	}

	protected override void Render(HtmlTextWriter writer)
	{
		using (new SPMonitoredScope("OrganizationList.Render"))
		{
			if (Organizations != null)
			{
				writer.Write(GenerateOrganizationListHtml(Organizations, MaxDisplayOrganization));
			}
		}
	}

	internal static string GenerateOrganizationListHtml(OrganizationProfile[] orgs, int maxDisplay)
	{
		StringBuilder stringBuilder = new StringBuilder();
		int num = Math.Min(orgs.Length, maxDisplay);
		for (int i = 0; i < num; i = checked(i + 1))
		{
			OrganizationProfile organizationProfile = orgs[i];
			if (i > 0)
			{
				stringBuilder.Append(StringResourceManager.GetString(LocStringId.ProfileChange_MultiVal_SeparatorText) + " ");
			}
			stringBuilder.Append(HttpUtility.HtmlEncode(organizationProfile.DisplayName));
		}
		if (maxDisplay < orgs.Length)
		{
			stringBuilder.Append(StringResourceManager.GetString(LocStringId.UserProfileViewer_OrganizationList_Trailing_Ellipsis));
		}
		return stringBuilder.ToString();
	}

	public OrganizationList()
	{
	}
}
