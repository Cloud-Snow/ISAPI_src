using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when partial changes are made to the user profile data store.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class CommitPartialException : UserProfileException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.CommitPartialException" /> class. </summary>
	/// <param name="msg">An error message that explains the reason for the exception.</param>
	public CommitPartialException(string msg)
		: base(msg)
	{
	}
}
