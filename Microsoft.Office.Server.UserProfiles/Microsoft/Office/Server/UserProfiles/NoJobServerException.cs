using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when a job server does not exist.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class NoJobServerException : UserProfileException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.NoJobServerException" /> class. </summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	public NoJobServerException(string msg)
		: base(msg)
	{
	}
}
