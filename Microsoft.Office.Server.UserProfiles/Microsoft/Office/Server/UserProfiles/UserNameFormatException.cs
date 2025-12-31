using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when the format of the user name is incorrect.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class UserNameFormatException : UserProfileException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserNameFormatException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string. </param>
	public UserNameFormatException(string msg)
		: base(msg)
	{
	}
}
