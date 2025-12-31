using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when changes are made but not saved to the user profile data store.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class CommitFailedException : UserProfileException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.CommitFailedException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string. </param>
	public CommitFailedException(string msg)
		: base(msg)
	{
	}
}
