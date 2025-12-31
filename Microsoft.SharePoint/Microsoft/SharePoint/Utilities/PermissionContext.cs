using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Specifies the context object to which a permission mask is applied.</summary>
[SubsetCallableType]
public enum PermissionContext
{
	/// <summary>Apply a permission mask to the current site.</summary>
	CurrentSite,
	/// <summary>Apply a permission mask to the current list.</summary>
	CurrentList,
	/// <summary>Apply a permission mask to the current list or document library item.</summary>
	CurrentItem,
	/// <summary>Apply a permission mask to the root site of the site collection.</summary>
	RootSite,
	/// <summary>Apply a permission mask to the current folder.</summary>
	CurrentFolder
}
