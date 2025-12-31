using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Indicates the results of a file transform.</summary>
[Obsolete("This member is obsolete.", false)]
[SubsetCallableIncludeObsoleteMember]
[SubsetCallableType]
public enum SPFileConversionResult
{
	/// <summary>The transform was successful.</summary>
	Success,
	/// <summary>The transform has been successfully completed.</summary>
	AlreadyCompleted,
	/// <summary>The transform is currently in the queue.</summary>
	Pending,
	AccessDenied,
	/// <summary>The specified transformer ID does not exist.</summary>
	NotAvailable,
	/// <summary>The transform is blocked by Information Rights Management.</summary>
	Blocked,
	BackendUnavailable,
	/// <summary>The transform did not succeed.</summary>
	Failure
}
