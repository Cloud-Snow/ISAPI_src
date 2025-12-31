using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when no Web context exists.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class NoWebContextException : UserProfileException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.NoWebContextException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string. </param>
	public NoWebContextException(string msg)
		: base(msg)
	{
	}
}
