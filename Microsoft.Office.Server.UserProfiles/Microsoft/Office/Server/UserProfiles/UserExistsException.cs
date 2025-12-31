using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when an attempt to create a user in the user profile data store fails because a duplicate user entry already exists.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class UserExistsException : UserProfileException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserExistsException" /> class. </summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	public UserExistsException(string msg)
		: base(msg)
	{
	}
}
