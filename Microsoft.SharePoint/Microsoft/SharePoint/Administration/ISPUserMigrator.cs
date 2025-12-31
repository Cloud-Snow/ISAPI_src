using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Provides support for migrating user accounts from one login name to another.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ISPUserMigrator
{
	/// <summary>Migrates the specified user account from one login name to another, optionally enforcing the Active Directory Domain Services Security ID (SID) history.</summary>
	/// <returns>true if at least the entry for the user was migrated.</returns>
	/// <param name="oldLogin">A string that contains the old login name.</param>
	/// <param name="newLogin">A string that contains the new login name.</param>
	/// <param name="enforceSidHistory">true to enforce SID history.</param>
	bool MigrateUserAccount(string oldLogin, string newLogin, bool enforceSidHistory);
}
