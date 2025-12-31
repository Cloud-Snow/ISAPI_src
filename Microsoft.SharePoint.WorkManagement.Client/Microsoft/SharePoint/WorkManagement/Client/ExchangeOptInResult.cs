namespace Microsoft.SharePoint.WorkManagement.Client;

public enum ExchangeOptInResult
{
	NoValue,
	Success,
	UnknownError,
	CouldNotConnectToExchange,
	CouldNotFindOrCreateMySite,
	UserAlreadyOptedIn,
	UserExchangeOperationPending,
	UnsupportedExchangeVersion,
	MissingEmailAddress,
	ExchangeWebServiceClientMissing,
	UnsupportedSharePointConfiguration,
	InvalidOrUnauthorizedUser,
	CouldNotActivateExchangeSyncFeatureOnSiteSubscription
}
