using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

[ClientCallableType(IsBeta = true)]
internal enum SharingOperationStatusCode
{
	CompletedSuccessfully = 0,
	AccessRequestsQueued = 1,
	NoResolvedUsers = -1,
	AccessDenied = -2,
	CrossSiteRequestNotSupported = -3,
	UnknowError = -4
}
