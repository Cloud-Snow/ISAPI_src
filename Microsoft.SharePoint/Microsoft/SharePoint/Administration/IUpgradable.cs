using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Administration;

/// <summary>Provides members for managing an upgradable object.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IUpgradable
{
	/// <summary>Gets a Boolean value that indicates whether the object can be upgraded.</summary>
	/// <returns>true if the object can be upgraded; otherwise, false.</returns>
	bool CanUpgrade { get; }

	/// <summary>Gets or sets a Boolean value that specifies whether the object needs to be upgraded.</summary>
	/// <returns>true to specify that the object needs to be upgraded; otherwise, false.</returns>
	bool NeedsUpgrade { get; set; }

	/// <summary>Gets additional information about the upgrade context for the object.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Upgrade.SPUpgradeContext" /> object that represents the upgrade context.</returns>
	SPUpgradeContext UpgradeContext { get; }

	/// <summary>Upgrades the object.</summary>
	void Upgrade();

	/// <summary>Upgrades the object with the option of upgrading child objects.</summary>
	/// <param name="includeChildren">true to upgrade the child objects; otherwise, false.           </param>
	void Upgrade(bool includeChildren);

	/// <summary>Invalidates computed property values for the object.</summary>
	void Invalidate();
}
