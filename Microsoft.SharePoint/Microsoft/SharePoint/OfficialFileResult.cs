using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>An enumeration which returns the result of the file versioning operation against a site object.</summary>
[SubsetCallableType]
public enum OfficialFileResult
{
	/// <summary> Indicates that a file versioning operation was successful.</summary>
	Success,
	/// <summary>Indicates that a file versioning operation was cancelled and that the client should be redirected to an alternate URL, such as a page displayed to the user that requested the operation that a file is already checked out to another user.</summary>
	MoreInformation,
	/// <summary>Indicates that a file versioning operation was rejected due to an unknown exception error which occurred during execution.</summary>
	InvalidConfiguration,
	/// <summary>Indicates that a file versioning operation was cancelled due to a missing target file.</summary>
	NotFound,
	/// <summary>Indicates that a file versioning operation was rejected due to exceeding the filesize limit of 50 megabytes.</summary>
	FileRejected,
	FileCheckedOut,
	/// <summary>Indicates that an unknown error caused a file versioning operation to fail, possibly due to undetermined network errors, or a failure on the client.</summary>
	UnknownError,
	InvalidArgument,
	InvalidRouterConfiguration,
	InvalidUser,
	FileMoveFailed,
	FileDeleteAccessDenied,
	ReplaceLinkFailed,
	RepositoryNotFound,
	FileExists
}
