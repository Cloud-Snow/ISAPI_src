using System;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a change to a <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> object’s membership in an <see cref="T:Microsoft.Office.Server.UserProfiles.OrganizationProfile" /> object.</summary>
[Obsolete("This class is no longer supported.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserProfileOrganizationMembershipChange : UserProfileChange
{
	private OrganizationMembershipType? m_membershipType;

	private OrganizationProfile m_orgProfile;

	private long m_orgRecordId;

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.UserProfiles.OrganizationMembershipType" /> associated with this change.</summary>
	public OrganizationMembershipType? MembershipType => m_membershipType;

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.UserProfiles.OrganizationProfile" /> object for this change.</summary>
	public OrganizationProfile OrganizationProfile
	{
		get
		{
			if (m_orgProfile == null)
			{
				OrganizationProfileManager organizationProfileManager = new OrganizationProfileManager(base.ProfileManager.UserProfileApplicationProxy, base.ProfileManager.PartitionID);
				m_orgProfile = organizationProfileManager.GetOrganizationProfile(m_orgRecordId);
			}
			return m_orgProfile;
		}
	}

	internal UserProfileOrganizationMembershipChange(ProfileManagerBase profileManager, SqlDataReader reader, bool loadProfile, ProfileBase profile)
		: base(profileManager, reader, loadProfile, profile)
	{
		if (base.ChangeType != ChangeTypes.Delete)
		{
			m_membershipType = (OrganizationMembershipType)(short)reader["NewValueData"];
		}
		m_orgRecordId = (long)reader["ChangedOrganizationId"];
	}
}
