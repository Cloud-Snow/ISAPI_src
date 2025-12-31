using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Specifies whether the user must have all of the rights specified in the permission mask to view a link, or only one of the rights specified in the permission mask.</summary>
[SubsetCallableType]
public enum PermissionMode
{
	/// <summary>The user must have all of the rights specified in the permission mask to view a link.</summary>
	All,
	/// <summary>The user must have only one of the rights specified in the permission mask to view a link.</summary>
	Any
}
