using System;
using System.Collections;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of site collections that can be migrated in a gradual upgrade from Windows SharePoint Services 2.0 to Windows SharePoint Services 3.0.</summary>
[Guid("49ECB7D3-FA4E-48e4-87B9-52CD9B5F1E80")]
[Obsolete("Gradual Upgrade is not supported in the current version of SharePoint.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[Upgradable]
public class SPMigratableSiteCollection : SPPersistedObject, ICollection<SPSite>, IEnumerable<SPSite>, IEnumerable, IMigratable
{
	/// <summary>Gets or sets a Boolean value that specifies whether all site collections in the collection are paired with Windows SharePoint Services 2.0 site collections.</summary>
	/// <returns>true to specify that all site collections in the collection are paired; otherwise, false.</returns>
	public bool IsPaired { get; set; }

	/// <summary>Gets a Boolean value that indicates whether the site collections in the collection can be migrated.</summary>
	/// <returns>true if the site collections can be migrated; otherwise, false.</returns>
	public bool CanMigrate => false;

	/// <summary>Gets the number of site collections in the collection.</summary>
	/// <returns>A 32-bit integer that indicates the number of site collections.</returns>
	public int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return 0;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the collection is read-only.</summary>
	/// <returns>true if the collection is read-only; otherwise, false.</returns>
	public bool IsReadOnly
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return false;
		}
	}

	/// <summary>Gets additional upgrade context.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Upgrade.SPUpgradeContext" /> object that represents additional upgrade context.</returns>
	public virtual SPUpgradeContext UpgradeContext => null;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPMigratableSiteCollection" /> class that is non-persistable.</summary>
	public SPMigratableSiteCollection()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPMigratableSiteCollection" /> class that is persistable.</summary>
	/// <param name="name">A string that contains the name of the migratable site collection.</param>
	/// <param name="parent">An <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> that represents the parent object that declares the migratable site collection.</param>
	public SPMigratableSiteCollection(string name, SPPersistedObject parent)
		: base(name, parent)
	{
	}

	/// <summary>Returns an enumerator to iterate through the collection. </summary>
	/// <returns>A System.Collections.IEnumerator interface.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<SPSite> GetEnumerator()
	{
		return null;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator IEnumerable.GetEnumerator()
	{
		return null;
	}

	/// <summary>Adds a site collection to the collection of migratable site collections.</summary>
	/// <param name="item">An <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the site collection to add to the collection.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Add(SPSite item)
	{
	}

	/// <summary>Determines whether the collection contains a specified site collection.</summary>
	/// <returns>true if the collection contains the specified site collection; otherwise, false.</returns>
	/// <param name="item">An <see cref="T:Microsoft.SharePoint.SPSite" /> object that specifies the site collection.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public bool Contains(SPSite item)
	{
		return false;
	}

	/// <summary>Removes all site collections from the collection.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Clear()
	{
	}

	/// <summary>Copies the site collections in the collection to an array of <see cref="T:Microsoft.SharePoint.SPSite" /> objects, starting at a specified array index.</summary>
	/// <param name="array">The array of <see cref="T:Microsoft.SharePoint.SPSite" /> objects to which to copy the collection.</param>
	/// <param name="arrayIndex">A 32-bit integer specifying the array index at which to start copying the collection.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void CopyTo(SPSite[] array, int arrayIndex)
	{
	}

	/// <summary>Removes the first occurrence of the specified site collection from the collection.</summary>
	/// <returns>true if the operation succeeds; otherwise, false.</returns>
	/// <param name="item">An <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the site collection to remove.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public bool Remove(SPSite item)
	{
		return false;
	}

	/// <summary>Migrates the site collections in the collection.</summary>
	public void Migrate()
	{
	}

	/// <summary>Migrates the settings of Windows SharePoint Services 2.0 site collections with which the site collections are paired, with the option of including all children.</summary>
	/// <param name="includeChildren">true to include children; otherwise, false.</param>
	public virtual void Migrate(bool includeChildren)
	{
	}

	/// <summary>Verifies that a root site collection is included in the current migration.</summary>
	/// <returns>true if a root site collection is included in the migration; false if the root site collection exists but is not included in the current migration and not yet migrated. </returns>
	public bool ValidateRootSite()
	{
		return false;
	}
}
