using System;
using System.Security.Permissions;
using System.Security.Principal;
using System.Threading;
using System.Web;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Mobile.WebControls;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.MobileControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MobileMySitePageNavigation : SPMobileLinkNavigation
{
	private static bool IsAnonymousAccess
	{
		get
		{
			IPrincipal currentPrincipal = Thread.CurrentPrincipal;
			if (currentPrincipal != null && currentPrincipal.Identity != null && currentPrincipal.Identity.IsAuthenticated)
			{
				return false;
			}
			return true;
		}
	}

	protected override bool DisplayNavigation
	{
		get
		{
			if (IsAnonymousAccess)
			{
				return false;
			}
			UserProfile userProfile = MySiteUserControlHelpers.GetUserProfile();
			string[] segments = SPAlternateUrl.ContextUri.Segments;
			string value = segments[checked(segments.Length - 1)];
			if (userProfile != null && userProfile.CanCreatePersonalSite && !string.IsNullOrEmpty(userProfile.UserProfileManager.MySiteHostUrl))
			{
				if (MobileUtility.WebAccountIsMyAccount(Web, Page) && "mblwp.aspx".Equals(value, StringComparison.OrdinalIgnoreCase))
				{
					return !Web.WebTemplate.Equals("SPSPERS", StringComparison.OrdinalIgnoreCase);
				}
				return true;
			}
			return false;
		}
	}

	public override string Text
	{
		get
		{
			if (string.IsNullOrEmpty(base.Text))
			{
				base.Text = WCUtil.Text(htmlEncode: false, LocStringId.Mobile_MySiteNavigation_Text);
			}
			return base.Text;
		}
	}

	public override string AccessKey
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (string.IsNullOrEmpty(base.AccessKey))
			{
				base.AccessKey = WCUtil.Text(htmlEncode: false, LocStringId.Mobile_MySiteNavigation_AccessKey);
			}
			return base.AccessKey;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override string GenerateUrl()
	{
		UserProfile userProfile = MySiteUserControlHelpers.GetUserProfile();
		if (userProfile != null)
		{
			return MobileUtility.GetMobileProfilePageUrl((string)userProfile["AccountName"].Value);
		}
		return string.Empty;
	}

	public MobileMySitePageNavigation()
	{
	}
}
