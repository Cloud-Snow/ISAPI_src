using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteData;

/// <summary>Obsolete. Represents an exception that is thrown when a user attempts to use a listing that does not exist.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ListingNotExistException : Exception
{
	private Guid m_LstID;

	/// <summary>Obsolete. Gets the GUID of the listing.</summary>
	/// <returns>System.Guid object that represents the unique identifier of the listing.</returns>
	public Guid LstID => m_LstID;

	/// <summary>Obsolete. Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Portal.SiteData.ListingNotExistException" /> class.</summary>
	/// <param name="message">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="LstID">The identifier of the listing.</param>
	/// <param name="inner">Not used.</param>
	public ListingNotExistException(string message, Guid LstID, Exception inner)
		: base(message, inner)
	{
		m_LstID = LstID;
	}
}
