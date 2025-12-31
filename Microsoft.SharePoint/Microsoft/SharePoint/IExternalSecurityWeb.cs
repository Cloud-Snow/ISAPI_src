using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Provides methods that return custom information about the security used in Microsoft Windows SharePoint Services for use in indexing by a search crawler on a portal.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IExternalSecurityWeb
{
	/// <summary>Initializes the external security provider.</summary>
	/// <param name="spSite">A <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the site collection.</param>
	/// <param name="spWeb">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</param>
	void Init(SPSite spSite, SPWeb spWeb);

	/// <summary>Returns the access control list (ACL) for a site or list in XML format.</summary>
	/// <returns>A string that contains the ACL.</returns>
	string GetPermission();

	/// <summary>Returns the security modification date for a site or list for the purpose of recrawling the site or list with the search crawler.</summary>
	/// <returns>A System.DateTime value that specifies the date and time that the site or list was last modified.</returns>
	DateTime GetLastModified();

	/// <summary>Returns a Boolean value that indicates whether anonymous access is enabled for a site.</summary>
	/// <returns>true if anonymous access is enabled for the site; otherwise, false.</returns>
	bool GetAnonymousState();

	/// <summary>Returns security properties used in indexing by a search crawler.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.ExternalSecurityWebProperty" /> array that contains the names and values of the properties.</returns>
	ExternalSecurityWebProperty[] GetProperties();
}
