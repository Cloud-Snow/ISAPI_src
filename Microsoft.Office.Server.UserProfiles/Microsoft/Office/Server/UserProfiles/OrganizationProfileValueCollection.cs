using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the values for an <see cref="T:Microsoft.Office.Server.UserProfiles.OrganizationProfile" /> property.</summary>
[Obsolete("This class is no longer supported.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class OrganizationProfileValueCollection : ProfileValueCollectionBase
{
	internal OrganizationProfileValueCollection(OrganizationProfile profile, string propertyName)
		: base(profile, profile.OrganizationProfileManager, profile.Properties.GetPropertyByName(propertyName))
	{
	}

	protected override void CheckUpdatePermissions()
	{
		UserProfile currentUser = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUser(base.Profile.UserProfileManager);
		if ((currentUser != null && currentUser.IsProfileAdmin) || base.Profile.CheckEditPermission(currentUser))
		{
			return;
		}
		throw new UnauthorizedAccessException();
	}
}
