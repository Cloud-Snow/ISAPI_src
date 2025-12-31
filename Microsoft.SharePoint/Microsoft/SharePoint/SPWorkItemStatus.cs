using System;

namespace Microsoft.SharePoint;

/// <summary>Specifies the current processing status of an <see cref="T:Microsoft.SharePoint.SPWorkItem" /> object instance. The value is passed to the <see cref="P:Microsoft.SharePoint.SPWorkItem.InternalState" /> property.</summary>
[Flags]
public enum SPWorkItemStatus
{
	/// <summary>Indicates that processing of the SPWorkItem object has not started.</summary>
	None = 0,
	/// <summary>Indicates that processing of the SPWorkItem object is in progress.</summary>
	InProgress = 1,
	/// <summary>Indicates that processing of the <see cref="T:Microsoft.SharePoint.SPWorkItem" /> object has been completed.</summary>
	Completed = 2,
	AutodeletedOld = 4,
	ExponentialBackoff = 8,
	ThrottledFetch = 0x10,
	/// <summary>Indicates that processing of the <see cref="T:Microsoft.SharePoint.SPWorkItem" /> object is either in the InProgress state or the Completed state.</summary>
	All = 3
}
