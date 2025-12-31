using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when a method fails and no error code is returned.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class NoErrorFeedBackException : UserProfileException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.NoErrorFeedBackException" /> class. </summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string</param>
	public NoErrorFeedBackException(string msg)
		: base(msg)
	{
	}
}
