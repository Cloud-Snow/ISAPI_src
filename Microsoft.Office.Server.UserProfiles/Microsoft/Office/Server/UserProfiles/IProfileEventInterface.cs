using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Executes an action whenever a user profile is about to be deleted.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IProfileEventInterface
{
	bool PreProfileDeleted(UserProfile profile);

	/// <summary>Returns a Boolean value that specifies whether the earlier profile of a given user has been deleted.</summary>
	/// <returns>If the profile of a given user has been deleted, true; otherwise false.</returns>
	/// <param name="context">The server context that contains contextual information about the source or destination.</param>
	/// <param name="profile">A <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> object representing the profile of a given user.</param>
	[Obsolete("use PreProfileDeleted(UserProfile profile) instead.")]
	bool PreProfileDeleted(ServerContext context, UserProfile profile);
}
