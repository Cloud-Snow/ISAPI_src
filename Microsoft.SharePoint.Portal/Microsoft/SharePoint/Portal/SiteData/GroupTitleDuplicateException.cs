using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteData;

/// <summary>Obsolete. Represents an exception that is thrown when a user attempts to create a duplicate group title.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class GroupTitleDuplicateException : Exception
{
	private string m_GroupTitle;

	/// <summary>Obsolete. Gets the duplicate group title.</summary>
	/// <returns>String. The duplicate group title.</returns>
	public string GroupTitle => m_GroupTitle;

	/// <summary>Obsolete. Initializes a new instance of the GroupTitleDuplicateException class.</summary>
	/// <param name="message">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="GroupTitle">The title of the group.</param>
	/// <param name="inner">Not used.</param>
	public GroupTitleDuplicateException(string message, string GroupTitle, Exception inner)
		: base(message, inner)
	{
		m_GroupTitle = GroupTitle;
	}
}
