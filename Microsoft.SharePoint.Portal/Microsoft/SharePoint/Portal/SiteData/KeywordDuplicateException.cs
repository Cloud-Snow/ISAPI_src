using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteData;

/// <summary>Obsolete. Represents an exception that is thrown when a user attempts to use a duplicate keyword.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class KeywordDuplicateException : Exception
{
	private string m_KeywordName;

	/// <summary>Obsolete. Gets the duplicate keyword name.</summary>
	/// <returns>String. The duplicate keyword name.</returns>
	public string KeywordName => m_KeywordName;

	/// <summary>Obsolete. Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Portal.SiteData.KeywordDuplicateException" /> class.</summary>
	/// <param name="message">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="KeywordName">The name of the keyword.</param>
	/// <param name="inner">Not used.</param>
	public KeywordDuplicateException(string message, string KeywordName, Exception inner)
		: base(message, inner)
	{
		m_KeywordName = KeywordName;
	}
}
