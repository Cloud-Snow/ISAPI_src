using System;
using System.Web;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.UserProfiles.AdminUI;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal static class ProfileManagerInstance
{
	internal static UserProfileApplicationProxy GetApplicationProxy()
	{
		SPContext current = SPContext.Current;
		if (current == null)
		{
			throw new UserProfileApplicationNotAvailableException();
		}
		if (!current.Site.WebApplication.Farm.CurrentUserIsAdministrator())
		{
			throw new UnauthorizedAccessException();
		}
		UserProfileApplicationProxy userProfileApplicationProxy;
		if (current.Site.WebApplication.IsAdministrationWebApplication)
		{
			string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ApplicationID");
			if (string.IsNullOrEmpty(value))
			{
				UserProfileApplication userProfileApplication = null;
				bool flag = false;
				Microsoft.Office.Server.Administration.UserProfileService value2 = SPFarm.Local.Services.GetValue<Microsoft.Office.Server.Administration.UserProfileService>();
				if (null != value2)
				{
					foreach (UserProfileApplication application in value2.Applications)
					{
						if (flag && application != null)
						{
							userProfileApplication = null;
							break;
						}
						if (application != null)
						{
							userProfileApplication = application;
							flag = true;
						}
					}
				}
				if (userProfileApplication == null)
				{
					if (flag)
					{
						throw new UserProfileApplicationNotAvailableException("Multiple User Profile Applications defined for this Farm: an application ID must be specified to access one of them.");
					}
					throw new UserProfileApplicationNotAvailableException("User Profile Application not found");
				}
				return UserProfileApplicationProxy.GetProxy(userProfileApplication);
			}
			userProfileApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
		}
		else
		{
			userProfileApplicationProxy = UserProfileApplicationProxy.GetProxy(SPServiceContext.Current);
		}
		if (!userProfileApplicationProxy.CheckAdministrationAccess(UserProfileApplicationAdminRights.ManageProfiles))
		{
			throw new UnauthorizedAccessException();
		}
		return userProfileApplicationProxy;
	}

	internal static ProfileManagerBase GetProfileManager(UserProfileApplicationProxy applicationProxy, string objectClass, Guid PartitionId)
	{
		if (string.Equals(objectClass, "user", StringComparison.OrdinalIgnoreCase))
		{
			return new UserProfileManager(applicationProxy, PartitionId, IgnoreUserPrivacy: false, isWithinProfileSync: true);
		}
		if (string.Equals(objectClass, "organization", StringComparison.OrdinalIgnoreCase))
		{
			return new OrganizationProfileManager(applicationProxy, PartitionId, ignorePrivacy: false, isWithinProfileSync: true);
		}
		if (string.Equals(objectClass, "group", StringComparison.OrdinalIgnoreCase))
		{
			return new MemberGroupManager(new UserProfileManager(applicationProxy, PartitionId, IgnoreUserPrivacy: false, isWithinProfileSync: true));
		}
		return null;
	}
}
