using System;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a change made to the user profile properties that has been recorded in the change log.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class UserProfileChange : ProfileBaseChange
{
	private string m_strAccountName;

	[Obsolete("Use base class'es ChangedProfile method instead.")]
	public UserProfile ChangedUser => base.ChangedProfile as UserProfile;

	[Obsolete("Use base class'es RecordId instead.")]
	internal long UserRecordId => base.RecordId;

	public string AccountName
	{
		get
		{
			if (string.IsNullOrEmpty(m_strAccountName))
			{
				UserProfile userProfile = (UserProfile)base.ChangedProfile;
				if (userProfile != null)
				{
					m_strAccountName = (string)userProfile["AccountName"].Value;
				}
			}
			return m_strAccountName;
		}
	}

	internal UserProfileChange(ProfileManagerBase profileManager, SqlDataReader reader, bool loadProfile, ProfileBase profile)
		: base(profileManager, reader, profile)
	{
		UserProfileManager userProfileManager = profileManager as UserProfileManager;
		if (profile == null && loadProfile)
		{
			if (userProfileManager != null)
			{
				if (reader["UserID"] != DBNull.Value)
				{
					base.ChangedProfile = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeUserProfile(userProfileManager, reader, hasTitle: false, null);
				}
			}
			else if (profileManager is OrganizationProfileManager)
			{
				if (!(this is UserProfileSingleValueChange) && !(this is UserProfileMultiValueChange))
				{
					throw new InvalidDataTypeException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfileChanges_cs3"), new object[1] { GetType().ToString() }));
				}
				base.ChangedProfile = profileManager.GetSafeProfile(reader);
			}
		}
		Guid safeGuid = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeGuid(reader["ChangedSourceId"]);
		object obj = reader["ChangedPropertyId"];
		if (userProfileManager != null && safeGuid != Guid.Empty && obj == DBNull.Value)
		{
			base.PrivacyPolicy = PrivacyPolicyManager.GetInstance(userProfileManager)[safeGuid];
		}
		if (base.ObjectType == ObjectTypes.UserProfile)
		{
			m_strAccountName = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(reader["NewValueData"]);
		}
	}
}
