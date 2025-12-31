using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteData;

/// <summary>Obsolete. Represents an exception that is thrown when a user attempts to use too many synonyms.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class TooManySynonymsException : ArgumentException
{
	private Guid m_KeywordGuid;

	private int m_Limit;

	/// <summary>Obsolete. Gets the GUID of the keyword.</summary>
	/// <returns>System.Guid. The unique identifier of the keyword.</returns>
	public Guid KeywordGuid => m_KeywordGuid;

	/// <summary>Obsolete. Gets the maximum number of synonyms allowed.</summary>
	/// <returns>Int32. The maximum number of synonyms allowed.</returns>
	public int Limit => m_Limit;

	/// <summary>Obsolete. Initializes a new instance of the TooManySynonymsException class.</summary>
	/// <param name="message">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="KeywordGuid">The GUID of the keyword.</param>
	/// <param name="Limit">The maximum number of synonyms.</param>
	/// <param name="inner">Not used.</param>
	public TooManySynonymsException(string message, Guid KeywordGuid, int Limit, Exception inner)
		: base(message, inner)
	{
		m_KeywordGuid = KeywordGuid;
		m_Limit = Limit;
	}
}
