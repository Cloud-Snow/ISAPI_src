using System;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a user's colleague in the organization.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class Colleague : PrivacyItem
{
	private UserProfile m_colleagueProfile;

	private bool m_bIsInWorkgroup;

	/// <summary>Gets the privacy policy associated with this colleague.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyPolicyItem" /> object representing the privacy policy associated with this colleague.</returns>
	public override PrivacyPolicyItem Policy => GetPolicy(m_objOwnerProfile);

	/// <summary>Gets or sets a value that indicates whether this colleague is part of a workgroup.</summary>
	/// <returns>true if this colleague is part of a workgroup; otherwise, false.</returns>
	public bool IsInWorkGroup
	{
		get
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForRead(m_objOwnerProfile);
			return m_bIsInWorkgroup;
		}
		set
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(m_objOwnerProfile);
			m_bIsInWorkgroup = value;
		}
	}

	/// <summary>Gets or sets the type of the colleague.</summary>
	/// <returns>One of the following: Peer, General, or UserSpecified.</returns>
	public ColleagueGroupType GroupType
	{
		get
		{
			return (ColleagueGroupType)base.GroupTypeInternal;
		}
		set
		{
			base.GroupTypeInternal = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal override Type ValidGroupEnumType => typeof(ColleagueGroupType);

	/// <summary>Gets the user profile of this colleague.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> object representing the profile of this colleague.</returns>
	public UserProfile Profile => m_colleagueProfile;

	/// <summary>Indicates whether this colleague is an assistant.</summary>
	/// <returns>true if this colleague is an assistant; otherwise, false.</returns>
	public bool IsAssistant
	{
		get
		{
			if (m_objOwnerProfile == null || m_colleagueProfile == null)
			{
				return false;
			}
			string text = (string)m_objOwnerProfile["Assistant"].Value;
			string value = (string)m_colleagueProfile["AccountName"].Value;
			if (!string.IsNullOrEmpty(text))
			{
				return text.Equals(value, StringComparison.OrdinalIgnoreCase);
			}
			return false;
		}
	}

	internal int MySiteHostCompatibilityVersion => m_objOwnerProfile.PrivacyItemLoader.MySiteHostCompatibilityVersion;

	internal Colleague(UserProfile ownerProfile, UserProfile colleague, ColleagueGroupType groupType, string strGroup, bool isInWorkGroup, Privacy privacyLevel)
		: base(ownerProfile)
	{
		m_colleagueProfile = colleague;
		if (m_colleagueProfile.ID == ownerProfile.ID)
		{
			throw new PrivacyItemException(StringResourceManager.GetString((MySiteHostCompatibilityVersion >= 15) ? "Exception_mylinks_cs11V15" : "Exception_mylinks_cs11"));
		}
		InitializeNewPrivacyItem(null, null, groupType, strGroup, privacyLevel);
		m_bIsInWorkgroup = isInWorkGroup;
		m_strTitle = (string)colleague["PreferredName"].Value;
		m_strUrl = GetPersonUrl(m_colleagueProfile);
		Commit();
	}

	internal Colleague(UserProfile ownerProfile, UserProfile colleague, long linkId, ColleagueGroupType groupType, string strGroup, bool isInWorkGroup, Privacy privacyLevel)
	{
		if (colleague == null)
		{
			throw new ArgumentNullException("colleague");
		}
		if (ownerProfile == null)
		{
			throw new ArgumentNullException("ownerProfile");
		}
		m_objOwnerProfile = ownerProfile;
		SetPropertyValues(linkId, (Microsoft.Office.Server.UserProfiles.PrivacyItemGroupType)groupType, strGroup, privacyLevel);
		m_colleagueProfile = colleague;
		m_bIsInWorkgroup = isInWorkGroup;
		m_strTitle = (string)m_colleagueProfile["PreferredName"].Value;
		m_strUrl = GetPersonUrl(m_colleagueProfile);
	}

	public override void Delete()
	{
		base.Delete();
	}

	/// <summary>Sets the property values of the colleague.</summary>
	/// <param name="dataReader">A SqlDataReader object that has columns that contain the properties of the colleague. </param>
	protected override void SetPropertyValues(SqlDataReader dataReader)
	{
		base.SetPropertyValues(dataReader);
		bool hasTitle = !Convert.IsDBNull(dataReader["PersonTitle"]);
		m_colleagueProfile = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeUserProfile(m_objOwnerProfile.ProfileManager, dataReader, hasTitle, "ColleagueRecordId");
		if (m_colleagueProfile == null)
		{
			throw new UserNotFoundException(StringResourceManager.GetString((MySiteHostCompatibilityVersion >= 15) ? "Exception_mylinks_cs12V15" : "Exception_mylinks_cs12"));
		}
		m_bIsInWorkgroup = dataReader.GetBoolean(4);
		m_strTitle = (string)m_colleagueProfile["PreferredName"].Value;
		m_strUrl = GetPersonUrl(m_colleagueProfile);
	}

	internal static PrivacyPolicyItem GetPolicy(UserProfile ownerProfile)
	{
		return PrivacyItem.GetPrivacyPolicy(PrivacyPolicyIdConstants.MyColleaguesOnMySite, ownerProfile);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="cmd"></param>
	protected internal override void AddCustomCommitFields(SqlCommand cmd)
	{
		cmd.Parameters.Add("@ColleagueRecordId", SqlDbType.BigInt).Value = m_colleagueProfile.RecordId;
		cmd.Parameters.Add("@LinkUserIdIsWorkgroup", SqlDbType.Bit).Value = m_bIsInWorkgroup;
	}

	private static string GetPersonUrl(UserProfile colleagueProfile)
	{
		string strValue = (string)colleagueProfile["AccountName"].Value;
		return Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetUserProfileURL(colleagueProfile.UserProfileManager.UserProfileApplicationProxy, colleagueProfile.UserProfileManager.PartitionID, "?accountname=", strValue);
	}
}
