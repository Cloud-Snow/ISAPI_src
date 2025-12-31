using System;

namespace Microsoft.SharePoint.Taxonomy;

/// <summary>An enumerated type defining the types of permissions.</summary>
[Flags]
public enum TaxonomyRights : ulong
{
	/// <summary />
	None = 0uL,
	/// <summary />
	EditTerm = 1uL,
	/// <summary />
	EditTermSet = 2uL,
	/// <summary />
	EditGroup = 4uL,
	/// <summary />
	AddTermSetEditPermissions = 8uL,
	/// <summary />
	ManageTermStore = 0x10uL,
	/// <summary />
	AddManageTermStorePermissions = 0x20uL,
	/// <summary />
	Contributor = 0x40uL,
	/// <summary />
	GroupManager = 0x80uL,
	/// <summary />
	TermStoreAdministrator = 0x100uL,
	/// <summary />
	All = 0xFFFuL
}
