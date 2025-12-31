using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteData;

/// <summary>Obsolete. Represents an exception that is thrown when an attempt is made to crawl an item that does not exist.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class CrawlItemNotExistException : Exception
{
	private Guid m_ItemID;

	/// <summary>Obsolete. Gets the GUID of the item.</summary>
	/// <returns>System.Guid object that represents the unique identifier of the item</returns>
	public Guid ItemID => m_ItemID;

	/// <summary>Obsolete. Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Portal.SiteData.CrawlItemNotExistException" /> class.</summary>
	/// <param name="message">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="ItemID">The identifier of the item.</param>
	/// <param name="inner">Not used.</param>
	public CrawlItemNotExistException(string message, Guid ItemID, Exception inner)
		: base(message, inner)
	{
		m_ItemID = ItemID;
	}
}
