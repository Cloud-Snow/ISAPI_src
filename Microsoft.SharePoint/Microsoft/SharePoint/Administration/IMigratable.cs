using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Administration;

/// <summary>Provides support for gradual upgrade by migrating paired objects from Windows SharePoint Services 2.0 to Windows SharePoint Services 3.0. </summary>
[Obsolete("Gradual Upgrade is not supported in the current version of SharePoint.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IMigratable
{
	/// <summary>Gets a value indicating whether an object is paired.</summary>
	/// <returns>true indicates the object is paired; otherwise, false.</returns>
	bool IsPaired { get; }

	/// <summary>Gets a value indicating whether an object can be migrated.</summary>
	/// <returns>true indicates the object can be migrated; otherwise, false.</returns>
	bool CanMigrate { get; }

	/// <summary>Gets additional upgrade context.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Upgrade.SPUpgradeContext" /> object. </returns>
	SPUpgradeContext UpgradeContext { get; }

	/// <summary>Migrates settings between paired objects.</summary>
	void Migrate();

	/// <summary>Migrates settings between paired objects with the option of including the object's children.</summary>
	/// <param name="includeChildren">true to include children; otherwise, false.</param>
	void Migrate(bool includeChildren);
}
