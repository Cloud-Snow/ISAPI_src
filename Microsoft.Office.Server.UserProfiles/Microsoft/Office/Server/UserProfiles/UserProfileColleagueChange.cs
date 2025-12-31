using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a change to a user profile that represents a colleague.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserProfileColleagueChange : UserProfileChange
{
	private long m_colleagueRecordId;

	private string m_colleagueAccountName;

	private UserProfile m_colleague;

	public long ColleagueRecordId => m_colleagueRecordId;

	public string ColleagueAccountName => m_colleagueAccountName;

	public UserProfile Colleague
	{
		get
		{
			if (m_colleague == null)
			{
				try
				{
					m_colleague = base.ProfileManager.GetProfile(m_colleagueRecordId) as UserProfile;
				}
				catch (UserNotFoundException)
				{
					return null;
				}
			}
			return m_colleague;
		}
	}

	internal UserProfileColleagueChange(ProfileManagerBase profileManager, SqlDataReader reader, bool loadProfile, ProfileBase profile)
		: base(profileManager, reader, loadProfile, profile)
	{
		m_colleagueRecordId = (long)reader["ChangedColleagueId"];
		m_colleagueAccountName = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(reader["NewValueData"]);
	}
}
