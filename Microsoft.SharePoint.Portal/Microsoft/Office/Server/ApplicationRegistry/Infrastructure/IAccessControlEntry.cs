using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Infrastructure;

/// <summary>Specifies access rights for a trustee (user, group, site, or service account) to perform Business Data Catalog application-specific implementations of common tasks. </summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IAccessControlEntry
{
	/// <summary>Gets the internal name of the user, group, site, or service account in the access control entry.</summary>
	/// <returns>The internal name of the user, group, site, or service account in the access control entry.</returns>
	string IdentityName { get; }

	/// <summary>Gets the display name of the user, group, site, or service account in the access control entry.</summary>
	/// <returns>The display name.</returns>
	string DisplayName { get; }

	/// <summary>Gets the Business Data Catalog that is contained in the access control entry.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Infrastructure.BdcRights" /> object containing the rights contained in the access control entry.</returns>
	BdcRights Rights { get; }
}
