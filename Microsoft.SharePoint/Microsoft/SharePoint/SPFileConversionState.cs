using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the conversion state for a file that is being transformed.</summary>
[Obsolete("This member is obsolete.", false)]
[SubsetCallableIncludeObsoleteMember]
[SubsetCallableType]
public enum SPFileConversionState
{
	/// <summary>The specified transformer ID does not exist.</summary>
	NotAvailable,
	/// <summary>The transform has not been initiated.</summary>
	Available,
	/// <summary>The transform is currently in the queue.</summary>
	Pending,
	/// <summary>The transform has successfully completed.</summary>
	Completed
}
