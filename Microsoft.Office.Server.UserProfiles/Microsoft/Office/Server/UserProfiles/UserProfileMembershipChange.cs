using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a change to a membership.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserProfileMembershipChange : UserProfileChange
{
	private long m_memberGroupId;

	private MemberGroup m_memberGroup;

	private string m_sourceReference;

	/// <summary>Gets the unique identifier (ID) for the member group.</summary>
	/// <returns>The unique identifier for the member group.</returns>
	public long MemberGroupId => m_memberGroupId;

	/// <summary>Gets the membership source unique reference for the member group.</summary>
	/// <returns>The source unique reference for a member group.</returns>
	public string SourceReference => m_sourceReference;

	/// <summary>Gets the member group for the membership.</summary>
	/// <returns>The member group for the membership.</returns>
	public MemberGroup MemberGroup
	{
		get
		{
			if (m_memberGroup == null)
			{
				MemberGroupManager memberGroups = (base.ProfileManager as UserProfileManager).GetMemberGroups();
				m_memberGroup = memberGroups[MemberGroupId];
			}
			return m_memberGroup;
		}
	}

	internal UserProfileMembershipChange(ProfileManagerBase profileManager, SqlDataReader reader, bool loadProfile, ProfileBase profile)
		: base(profileManager, reader, loadProfile, profile)
	{
		m_memberGroupId = (long)reader["ChangedMemberGroupId"];
		m_sourceReference = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(reader["NewValueData"]);
	}
}
