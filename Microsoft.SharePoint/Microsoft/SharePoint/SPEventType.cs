using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the type of event for a list, list item, document, or document library to which an alert responds.</summary>
[SubsetCallableType]
public enum SPEventType
{
	/// <summary>Additions to the list or list item.</summary>
	Add = 1,
	/// <summary>All changes made in a list or list item.</summary>
	Modify = 2,
	/// <summary>Deletion of a list or list item.</summary>
	Delete = 4,
	/// <summary>Changes in Web discussions.</summary>
	Discussion = 4080,
	/// <summary>All events pertaining to the list or list item.</summary>
	All = -1
}
