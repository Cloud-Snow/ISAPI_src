using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a custom change to a <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> object.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserProfileCustomChange : UserProfileChange
{
	private string m_customHtml;

	/// <summary>Gets the custom HTML to display about this change in the news feed.</summary>
	public string CustomHtml => m_customHtml;

	internal UserProfileCustomChange(ProfileManagerBase profileManager, SqlDataReader reader, bool loadProfile, ProfileBase profile)
		: base(profileManager, reader, loadProfile, profile)
	{
		m_customHtml = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeString(reader["NewValueData"]);
	}
}
