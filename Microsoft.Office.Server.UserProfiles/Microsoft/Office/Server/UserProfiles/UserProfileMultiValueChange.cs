using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a change to multiple values of a property.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserProfileMultiValueChange : UserProfilePropertyValueChange
{
	/// <summary>Gets the values that have changed in a property.</summary>
	/// <returns>The values that have changed in a property.</returns>
	public object ChangedValue => GetNewValue();

	internal UserProfileMultiValueChange(ProfileManagerBase profileManager, SqlDataReader reader, bool loadProfile, ProfileBase profile)
		: base(profileManager, reader, loadProfile, profile)
	{
		base.NewValueInternal = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeObject(reader["NewValueData"]);
	}
}
