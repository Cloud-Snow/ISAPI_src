using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the type of object.</summary>
[SubsetCallableTreatAsExternalType]
public enum SPObjectType
{
	/// <summary>The object is a site.</summary>
	Web,
	/// <summary>The object is a list.</summary>
	List,
	/// <summary>The object is a list item.  </summary>
	Item,
	/// <summary>Unused.</summary>
	Max
}
