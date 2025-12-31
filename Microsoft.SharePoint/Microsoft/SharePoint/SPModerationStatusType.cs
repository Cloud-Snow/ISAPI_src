using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies values for content approval status of items in lists and document libraries.</summary>
[SubsetCallableType]
public enum SPModerationStatusType
{
	/// <summary>The last major version of the item is displayed in the public views of the list or document library.</summary>
	Approved,
	/// <summary>The last major version of the item is not displayed in the public views of the list or document library.</summary>
	Denied,
	/// <summary>The decision about displaying the item in public views of the list or document library is pending.</summary>
	Pending,
	/// <summary>The item minor version is being edited and is not ready for approval.   </summary>
	Draft,
	/// <summary>The decision about displaying the item in public views of list or document library is pending and will be processed by a timer service.  </summary>
	Scheduled
}
