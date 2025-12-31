using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Provides an interface that encapsulates a migrator delegate.</summary>
[Obsolete("Gradual Upgrade is not supported in the current version of SharePoint.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IMigrator
{
	/// <summary>Gets a Boolean value that indicates whether the migrator is applicable to the current object.</summary>
	/// <returns>true if the migrator is applicable to the current object; otherwise, false.</returns>
	bool IsApplicable { get; }

	/// <summary>Gets a Boolean value that indicates whether the migration can be performed.</summary>
	/// <returns>true if the migration can be performed; otherwise, false.</returns>
	bool CanMigrate { get; }

	/// <summary>Executes migration of the object. </summary>
	void Migrate();
}
