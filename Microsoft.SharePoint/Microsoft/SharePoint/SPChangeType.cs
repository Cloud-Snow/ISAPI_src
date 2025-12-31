using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the type of change to return through a query against the change log.</summary>
[ClientCallableType(Name = "ChangeType", ServerTypeId = "{dc90936b-e6fd-45dd-b1c6-431d497ecd70}")]
[SubsetCallableType]
public enum SPChangeType
{
	NoChange,
	/// <summary>An item is added within the scope of a list, site, site collection, or content database.</summary>
	Add,
	/// <summary>An item is modified within the scope of a list, site, site collection, or content database.</summary>
	Update,
	/// <summary>An item is deleted within the scope of a list, site, site collection, or content database.</summary>
	[ClientCallable(Name = "DeleteObject")]
	Delete,
	/// <summary>The leaf in a URL is renamed.</summary>
	Rename,
	/// <summary>Involves the renaming of a non-leaf section within a URL. The item was moved away from the location within the Web site specified by the change. The log will contain either a MoveAway or a MoveInto value for any given change, but not both. If possible, the change is represented as MoveInto.</summary>
	MoveAway,
	/// <summary>Involves the renaming of a non-leaf section within a URL. The item was moved into the location within the Web site specified by the change. The log will contain either a MoveAway or a MoveInto value for any given change, but not both.  If possible, the change is represented as MoveInto.</summary>
	MoveInto,
	/// <summary>An object is restored from a backup.</summary>
	Restore,
	/// <summary>A role definition is added.</summary>
	RoleAdd,
	/// <summary>A role definition is deleted.</summary>
	RoleDelete,
	/// <summary>A role definition is updated.</summary>
	RoleUpdate,
	/// <summary>A user is given permissions to a list with unique permissions.</summary>
	AssignmentAdd,
	/// <summary>Permissions are removed for a user in a list with unique permissions.</summary>
	AssignmentDelete,
	/// <summary>A user is added to a group.</summary>
	MemberAdd,
	/// <summary>A user is removed from a group.</summary>
	MemberDelete,
	/// <summary>Changes are made that are global within the scope of the change collection.</summary>
	SystemUpdate,
	/// <summary>A change in navigation is made.</summary>
	Navigation,
	ScopeAdd,
	ScopeDelete,
	ListContentTypeAdd,
	ListContentTypeDelete,
	Dirty
}
