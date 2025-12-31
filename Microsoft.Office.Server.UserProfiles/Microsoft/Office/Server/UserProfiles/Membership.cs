using System;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.UserProfiles.Cache;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a single user's membership in a single member group.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class Membership : PrivacyItem
{
	private MemberGroup m_MemberGroup;

	/// <summary>Gets the privacy policy for a specified membership.</summary>
	/// <returns>The privacy policy for a specified membership.</returns>
	public override PrivacyPolicyItem Policy => GetPrivacyPolicy(m_MemberGroup.SourceInternal);

	/// <summary>Gets and sets the type of membership group.</summary>
	/// <returns>The type of membership group.</returns>
	public MembershipGroupType GroupType
	{
		get
		{
			return (MembershipGroupType)base.GroupTypeInternal;
		}
		set
		{
			base.GroupTypeInternal = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal override Type ValidGroupEnumType => typeof(MembershipGroupType);

	/// <summary>Gets the membership group.</summary>
	/// <returns>The member group for the membership.</returns>
	public MemberGroup MembershipGroup => m_MemberGroup;

	internal Membership(UserProfile ownerProfile, MemberGroup memberGroup, MembershipGroupType groupType, string groupName, Privacy privacyLevel)
		: base(ownerProfile)
	{
		m_MemberGroup = memberGroup;
		InitializeNewPrivacyItem(null, null, groupType, groupName, privacyLevel);
		m_strTitle = memberGroup.DisplayName;
		m_strUrl = memberGroup.Url;
		Commit();
	}

	internal Membership(UserProfile ownerProfile, SqlDataReader reader)
		: base(ownerProfile, reader)
	{
	}

	internal Membership(UserProfile ownerProfile, MemberGroup memberGroup, Microsoft.Office.Server.UserProfiles.Cache.UserMembershipData membershipData)
		: base(ownerProfile)
	{
		if (ownerProfile == null)
		{
			throw new ArgumentNullException("ownerProfile");
		}
		if (memberGroup == null)
		{
			throw new ArgumentNullException("memberGroup");
		}
		if (membershipData == null)
		{
			throw new ArgumentNullException("membershipData");
		}
		SetPropertyValues(membershipData.ID, (Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType)membershipData.GroupType, membershipData.GroupTitle, (Privacy)membershipData.ItemSecurity);
		m_MemberGroup = memberGroup;
		m_strTitle = memberGroup.DisplayName;
		m_strUrl = memberGroup.Url;
	}

	/// <summary>Sets the property values of a membership.</summary>
	/// <param name="dataReader">A SqlDataReader object that has columns that contain the properties of a membership.</param>
	protected override void SetPropertyValues(SqlDataReader dataReader)
	{
		base.SetPropertyValues(dataReader);
		m_MemberGroup = new MemberGroup(m_objOwnerProfile.ProfileManager, dataReader, useGenericColumnNames: false);
		m_strTitle = m_MemberGroup.DisplayName;
		m_strUrl = m_MemberGroup.Url;
	}

	/// <summary>Commits changes made to a membership.</summary>
	public override void Commit()
	{
		if (m_bIsNewLink)
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsAdmin(m_objOwnerProfile.ProfileManager.UserProfileApplicationProxy);
		}
		base.Commit();
	}

	/// <summary>Deletes a membership.</summary>
	public override void Delete()
	{
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsAdmin(m_objOwnerProfile.ProfileManager.UserProfileApplicationProxy);
		base.Delete();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="cmd"></param>
	protected internal override void AddCustomCommitFields(SqlCommand cmd)
	{
		cmd.Parameters.Add("@LinkMemberGroupId", SqlDbType.BigInt).Value = m_MemberGroup.Id;
	}
}
