using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Abstract class that is used to migrate content from an earlier version of Windows SharePoint Services to the current one.</summary>
[Obsolete("Gradual Upgrade is not supported in the current version of SharePoint.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPMigrator : SPDelegate, IMigrator
{
	private object ToObject => base.Object;

	/// <summary>Gets a Boolean value that indicates whether the migrator is applicable.</summary>
	/// <returns>true if the migrator is applicable; otherwise, false.</returns>
	public override bool IsApplicable => base.IsApplicable;

	/// <summary>Gets a Boolean value that indicates whether the migrator can migrate content in the upgrade.</summary>
	/// <returns>A Boolean value that indicates whether content can be migrated.</returns>
	public virtual bool CanMigrate
	{
		get
		{
			bool flag = true;
			if (ToObject is IUpgradable upgradable)
			{
				flag = !upgradable.NeedsUpgrade;
				if (!flag)
				{
					throw new SPUpgradeException(SPResource.GetString("NoSideBySidePendingInPlaceUpgrade"));
				}
			}
			return flag;
		}
	}

	/// <summary>Executes migration of content between versions.</summary>
	public abstract void Migrate();

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Upgrade.SPMigrator" /> class.</summary>
	protected SPMigrator()
	{
	}
}
