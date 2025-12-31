using System;
using System.Globalization;
using System.Security.Permissions;
using System.Security.Principal;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Infrastructure;

/// <summary>Provides derived classes for the IndividualAccessControlEntry class and represents access rights for a Microsoft Windows trustee (user, group, or service account) to perform Business Data Catalog application-specific implementations of common tasks. </summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class WindowsAccessControlEntry : IndividualAccessControlEntry
{
	private string cachedSddlForm;

	/// <summary>Gets a string containing the Security Descriptor Definition Language for the access control entry.</summary>
	/// <returns>The Security Descriptor Definition Language for the access control entry.</returns>
	public string Sddl
	{
		get
		{
			if (cachedSddlForm == null)
			{
				NTAccount nTAccount = new NTAccount(base.IdentityName);
				SecurityIdentifier securityIdentifier = null;
				try
				{
					securityIdentifier = (SecurityIdentifier)nTAccount.Translate(typeof(SecurityIdentifier));
				}
				catch (IdentityNotMappedException innerException)
				{
					throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_IndividualAccessControlEntry_BadAce), new object[1] { base.IdentityName }), innerException);
				}
				cachedSddlForm = securityIdentifier.ToString();
			}
			return cachedSddlForm;
		}
	}

	/// <param name="identityName">The name of the identity, for example, domainA\\usernameB.</param>
	public WindowsAccessControlEntry(string identityName)
		: base(identityName)
	{
	}

	/// <param name="identityName">The name of the identity, for example, domainA\\usernameB.</param>
	/// <param name="rights">The rights for the identity.</param>
	public WindowsAccessControlEntry(string identityName, BdcRights rights)
		: base(identityName, rights)
	{
	}

	/// <param name="identityName">The name of the identity, for example, domainA\\usernameB.</param>
	/// <param name="displayName">The display name of the identity, for example, firstnameF lastnameL.</param>
	/// <param name="rights">The rights for the identity.</param>
	public WindowsAccessControlEntry(string identityName, string displayName, BdcRights rights)
		: base(identityName, displayName, rights)
	{
	}
}
