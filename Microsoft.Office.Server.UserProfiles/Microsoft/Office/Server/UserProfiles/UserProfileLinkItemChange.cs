using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a change to a link item of a user profile.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserProfileLinkItemChange : UserProfileChange
{
	private long m_linkId;

	private string m_url;

	/// <summary>Gets the unique identifier (ID) of the link item that has changed.</summary>
	/// <returns>The ID of the link.</returns>
	public long LinkId => m_linkId;

	/// <summary>Gets the URL of the link item that has changed.</summary>
	/// <returns>The URL of the link item that has changed.</returns>
	public string Url => m_url;

	internal UserProfileLinkItemChange(ProfileManagerBase profileManager, SqlDataReader reader, bool loadProfile, ProfileBase profile)
		: base(profileManager, reader, loadProfile, profile)
	{
		m_linkId = (long)reader["ChangedLinkId"];
		m_url = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(reader["NewValueData"]);
	}
}
