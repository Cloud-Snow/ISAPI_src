using System;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the anniversary of a user's date property, such as their birthday. The event is fires once per year.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserProfileAnniversaryChange : UserProfilePropertyValueChange
{
	private DateTime m_anniversaryDate;

	/// <summary>Gets the DateTime object of the anniversary.</summary>
	/// <returns>The DateTime object of the anniversary.</returns>
	public DateTime Anniversary => m_anniversaryDate;

	internal UserProfileAnniversaryChange(ProfileManagerBase profileManager, SqlDataReader reader, bool loadProfile, ProfileBase profile)
		: base(profileManager, reader, loadProfile, profile)
	{
		m_anniversaryDate = (DateTime)reader["NewValueData"];
	}
}
