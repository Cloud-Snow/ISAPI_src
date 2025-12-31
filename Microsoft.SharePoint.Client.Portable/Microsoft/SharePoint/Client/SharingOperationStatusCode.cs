namespace Microsoft.SharePoint.Client;

public enum SharingOperationStatusCode
{
	CompletedSuccessfully = 0,
	AccessRequestsQueued = 1,
	NoResolvedUsers = -1,
	AccessDenied = -2,
	CrossSiteRequestNotSupported = -3,
	UnknowError = -4
}
