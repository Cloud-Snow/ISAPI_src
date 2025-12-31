namespace Microsoft.SharePoint.WorkManagement.Client;

public enum ExchangeSyncResult
{
	NoValue,
	Success,
	UnknownError,
	CouldNotConnectToExchange,
	CouldNotGetUserCredentials,
	CouldNotKickoffJob,
	SyncWithErrors
}
