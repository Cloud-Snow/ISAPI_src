using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies a list template category type for use on the Create page.</summary>
[SubsetCallableType]
public enum SPListCategoryType
{
	/// <summary>Specifies Web Pages. Value = 0.</summary>
	None,
	/// <summary>Specifies Libraries. Value = 1. </summary>
	Libraries,
	/// <summary>Specifies Communications. Value = 2.</summary>
	Communications,
	/// <summary>Specifies Tracking. Value = 3.</summary>
	Tracking,
	/// <summary>Specifies Custom Lists. Value = 4.</summary>
	CustomLists
}
