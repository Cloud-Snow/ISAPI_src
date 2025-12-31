using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Infrastructure;

/// <summary>Represents access rights for a trustee (user, group, or service account) to perform Business Data Catalog application-specific implementations of common tasks. </summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class IndividualAccessControlEntry : IAccessControlEntry
{
	private string identityName;

	private string displayName;

	private BdcRights rightsMask;

	/// <summary>Gets the internal name of the user, group, or service account in the access control entry.</summary>
	public string IdentityName => identityName;

	/// <summary>Gets the display name of the user, group, or service account in the access control entry.</summary>
	public string DisplayName => displayName;

	/// <summary>Gets the Business Data Catalog rights contained in the access control entry.</summary>
	public BdcRights Rights => rightsMask;

	/// <param name="identityName">The name of the identity, for example, domainA\\usernameB.</param>
	public IndividualAccessControlEntry(string identityName)
	{
		if (identityName == null)
		{
			throw new ArgumentNullException("identityName");
		}
		this.identityName = identityName;
	}

	/// <param name="identityName">The name of the identity, for example, domainA\\usernameB.</param>
	/// <param name="rights">The rights for the identity.</param>
	public IndividualAccessControlEntry(string identityName, BdcRights rights)
	{
		if (identityName == null)
		{
			throw new ArgumentNullException("identityName");
		}
		this.identityName = identityName;
		rightsMask = rights;
	}

	/// <param name="identityName">The name of the identity, for example, domainA\\usernameB.</param>
	/// <param name="displayName">The display name of the identity, for example, firstnameF lastnameL.</param>
	/// <param name="rights">The rights for the identity.</param>
	public IndividualAccessControlEntry(string identityName, string displayName, BdcRights rights)
	{
		if (identityName == null)
		{
			throw new ArgumentNullException("identityName");
		}
		if (displayName == null)
		{
			throw new ArgumentNullException("displayName");
		}
		this.identityName = identityName;
		this.displayName = displayName;
		rightsMask = rights;
	}
}
