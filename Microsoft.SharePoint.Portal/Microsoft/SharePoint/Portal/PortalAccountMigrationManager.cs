using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal;

/// <summary>Provides account migration support for an Office SharePoint Server application.</summary>
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PortalAccountMigrationManager : ISPUserMigrator, ISPGroupMigrator
{
	public PortalAccountMigrationManager()
	{
	}

	public bool MigrateUserAccount(string oldLogin, string newLogin, bool enforceSidHistory)
	{
		return false;
	}

	public bool MigrateGroup(string oldName, string newName)
	{
		return false;
	}

	/// <summary>Updates Office SharePoint Server with the new user information for the specified user and ensures that the old user’s security identifier (SID) is part of the SID history of the new user before doing the migration.</summary>
	/// <returns>Throws an exception if a fatal error is encountered; otherwise, returns true.</returns>
	/// <param name="strOldAccountName">The old, pre-migration Windows NT login (e.g., domain\username) of the migrated user.</param>
	/// <param name="strNewAccountName">The new, post-migration Windows NT login (e.g., domain\username) for the migrated user.</param>
	public static bool MigrateAccount(string strOldAccountName, string strNewAccountName)
	{
		throw new NotImplementedException();
	}

	/// <param name="strOldAccountName"></param>
	/// <param name="strNewAccountName"></param>
	/// <param name="bEnforceSidHistory"></param>
	public static bool MigrateAccount(string strOldAccountName, string strNewAccountName, bool bEnforceSidHistory)
	{
		throw new NotImplementedException();
	}
}
