using System;
using System.Security;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteData;

/// <summary>Obsolete. Represents an exception that is thrown when the user calling the method does not have the correct privileges.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class NotEnoughPrivilegeException : SecurityException
{
	private Guid m_CatOrLstID;

	/// <summary>Obsolete. Gets the GUID of the area or listing.</summary>
	/// <returns>System.Guid object that represents the unique identifier of the area or listing.</returns>
	public Guid CatOrLstID => m_CatOrLstID;

	/// <summary>Obsolete. Initializes an instance of the <see cref="T:Microsoft.SharePoint.Portal.SiteData.NotEnoughPrivilegeException" /> class.</summary>
	/// <param name="message">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="CatOrLstID">The identifier of the area or listing.</param>
	/// <param name="inner">Not used.</param>
	public NotEnoughPrivilegeException(string message, Guid CatOrLstID, Exception inner)
		: base(message, inner)
	{
		m_CatOrLstID = CatOrLstID;
	}
}
