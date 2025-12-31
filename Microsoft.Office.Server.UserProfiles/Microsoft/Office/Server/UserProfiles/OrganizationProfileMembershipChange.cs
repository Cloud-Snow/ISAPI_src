using System;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents one change to the membership of an <see cref="T:Microsoft.Office.Server.UserProfiles.OrganizationProfile" /> object.</summary>
[Obsolete("This class is no longer supported.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class OrganizationProfileMembershipChange : OrganizationProfileChange
{
	private OrganizationMembershipType? m_membershipType = null;

	private long m_memberRecordId;

	private UserProfile m_member;

	/// <summary>Gets the membership type of the member that is affected by this change.</summary>
	public OrganizationMembershipType? MembershipType => m_membershipType;

	/// <summary>Gets the user profile member that is affected by this change.</summary>
	public UserProfile Member
	{
		get
		{
			if (m_member == null)
			{
				UserProfileManager userProfileManager = new UserProfileManager(base.ProfileManager.UserProfileApplicationProxy, base.ProfileManager.PartitionID);
				try
				{
					m_member = (UserProfile)userProfileManager.GetProfile(m_memberRecordId);
				}
				catch (UserNotFoundException)
				{
					m_member = null;
				}
			}
			return m_member;
		}
	}

	internal OrganizationProfileMembershipChange(ProfileManagerBase profileManager, SqlDataReader reader, bool loadProfile, ProfileBase profile)
		: base(profileManager, reader, loadProfile, profile)
	{
		if (base.ChangeType != ChangeTypes.Delete)
		{
			m_membershipType = (OrganizationMembershipType)reader["NewValueData"];
		}
		m_memberRecordId = (long)reader["ChangedUserId"];
	}
}
