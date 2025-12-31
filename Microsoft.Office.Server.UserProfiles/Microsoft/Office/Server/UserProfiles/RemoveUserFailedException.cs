using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when an attempt to remove a user from the user profile data store fails.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class RemoveUserFailedException : UserProfileException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.RemoveUserFailedException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	public RemoveUserFailedException(string msg)
		: base(msg)
	{
	}
}
