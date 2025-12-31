using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteData;

/// <summary>Obsolete. Represents an exception that is thrown when a user attempts to specify too many audiences.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class TooManyAudienceException : ArgumentException
{
	private Guid m_LstID;

	private int m_Limit;

	/// <summary>Obsolete. Gets the unique identifier of the listing.</summary>
	/// <returns>System.Guid. The unique identifier of the listing.</returns>
	public Guid LstID => m_LstID;

	/// <summary>Obsolete. Gets the maximum number of audiences allowed.</summary>
	/// <returns>Int32. The maximum number of audiences allowed.</returns>
	public int Limit => m_Limit;

	/// <summary>Obsolete. Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Portal.SiteData.TooManyAudienceException" /> class.</summary>
	/// <param name="message">An error message that explains the reason for the exception, or an empty string. </param>
	/// <param name="LstID">The identifier of the listing.</param>
	/// <param name="Limit">The maximum number of audiences allowed.</param>
	/// <param name="inner">Not used.</param>
	public TooManyAudienceException(string message, Guid LstID, int Limit, Exception inner)
		: base(message, inner)
	{
		m_LstID = LstID;
		m_Limit = Limit;
	}
}
