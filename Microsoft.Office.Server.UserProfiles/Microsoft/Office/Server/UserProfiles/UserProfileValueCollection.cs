using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a collection of user profile values.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class UserProfileValueCollection : ProfileValueCollectionBase
{
	/// <summary>Determines whether the current user has permission to change a profile property value. Throws an <see cref="T:System.UnauthorizedAccessException" /> if the current user does not have permission to make the change.</summary>
	protected override void CheckUpdatePermissions()
	{
		UserProfileManager userProfileManager = base.ProfileManager as UserProfileManager;
		UserProfile userProfile = base.Profile as UserProfile;
		if (!userProfile.IsSelf)
		{
			userProfile = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUser(userProfileManager);
		}
		if (userProfileManager.IsProfileAdmin || base.Profile.CheckEditPermission(userProfile))
		{
			if (base.Property.IsSection)
			{
				throw new PropertyNotDefinedException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_cs3"), new object[1] { base.Property.Name }));
			}
			if (!(base.Profile as UserProfile).HasFullAccessRights && !(base.Profile as UserProfile).CheckEditPermission(userProfile))
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfile_cs4"));
			}
			if (!base.Property.IsAdminEditable)
			{
				throw new PropertyNotEditableException(StringResourceManager.GetString("Exception_UserProfile_cs5"));
			}
			if (!base.Property.IsUserEditable && base.Property.IsAdminEditable && !userProfileManager.IsProfileAdmin)
			{
				throw new PropertyNotEditableException(StringResourceManager.GetString("Exception_UserProfile_cs6"));
			}
			return;
		}
		throw new UnauthorizedAccessException();
	}

	internal UserProfileValueCollection(UserProfile profile, UserProfileManager mgr, string propertyName, object[] propertyValue, bool bPlaceHolder)
		: base(profile, mgr, bPlaceHolder ? new ProfileSubtypeProperty(profile.ProfileManagerBase.UserProfileApplicationProxy, profile.PartitionID, new ProfileTypeProperty(profile.ProfileManagerBase.UserProfileApplicationProxy, profile.PartitionID, new CoreProperty(profile.ProfileManagerBase.UserProfileApplicationProxy, profile.PartitionID, Microsoft.Office.Server.UserProfiles.GroupPropertyId.SourceReference)), 0) : profile.Properties.GetPropertyByName(propertyName))
	{
		if (propertyValue != null)
		{
			base.InnerList.AddRange(propertyValue);
		}
	}
}
