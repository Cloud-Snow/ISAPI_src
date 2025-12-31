using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteData;

/// <summary>Obsolete. Represents an exception that is thrown when an attempt is made to search deeper than the specified search scope.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AreaTooDeepException : Exception
{
	private Guid m_CatID;

	/// <summary>Obsolete. Gets the GUID of the area.</summary>
	/// <returns>System.Guid object that represents the unique identifier of the area.</returns>
	public Guid CatID => m_CatID;

	/// <summary>Obsolete. Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Portal.SiteData.AreaTooDeepException" /> class.</summary>
	/// <param name="message">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="CatID">The identifier of the area.</param>
	/// <param name="inner">Not used.</param>
	public AreaTooDeepException(string message, Guid CatID, Exception inner)
		: base(message, inner)
	{
		m_CatID = CatID;
	}
}
