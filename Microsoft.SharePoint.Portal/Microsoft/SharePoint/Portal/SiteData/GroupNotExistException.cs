using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteData;

/// <summary>Obsolete. Represents an exception that is thrown when a user attempts to use a group that does not exist.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class GroupNotExistException : Exception
{
	private string m_GroupTitle;

	/// <summary>Obsolete. Gets the title of the group that does not exist in the database.</summary>
	/// <returns>String. The title of the group that does not exist in the database.</returns>
	public string GroupTitle => m_GroupTitle;

	/// <summary>Obsolete. Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Portal.SiteData.GroupNotExistException" /> class.</summary>
	/// <param name="message">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="GroupTitle">The title of the group.</param>
	/// <param name="inner">Not used.</param>
	public GroupNotExistException(string message, string GroupTitle, Exception inner)
		: base(message, inner)
	{
		m_GroupTitle = GroupTitle;
	}
}
