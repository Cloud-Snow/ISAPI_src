using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the type of item that an alert applies to.</summary>
[SubsetCallableType]
public enum SPAlertType
{
	/// <summary>Applies to a list.</summary>
	List,
	/// <summary>Applies to a list item.</summary>
	Item,
	/// <summary>Applies to a custom object.</summary>
	Custom
}
