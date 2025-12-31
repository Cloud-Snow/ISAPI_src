using System;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents one generic change to an <see cref="T:Microsoft.Office.Server.UserProfiles.OrganizationProfile" /> object.</summary>
[Obsolete("This class is no longer supported.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class OrganizationProfileChange : ProfileBaseChange
{
	internal OrganizationProfileChange(ProfileManagerBase profileManager, SqlDataReader reader, bool loadProfile, ProfileBase profile)
		: base(profileManager, reader, profile)
	{
		if (!(profileManager is OrganizationProfileManager organizationProfileManager))
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileChanges_cs2"), new object[2] { "profileManager", "OrganizationProfileManager" }));
		}
		if (profile == null && loadProfile)
		{
			base.ChangedProfile = organizationProfileManager.GetSafeProfile(reader);
		}
	}
}
