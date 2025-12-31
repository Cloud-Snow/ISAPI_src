namespace Microsoft.Office.Server.SiteProvisioning;

internal enum SiteProvisioningExceptionType
{
	Unknown,
	RootSiteEmpty,
	ElevatedRootSiteNotFound,
	SiteNamingConflict,
	LanguageNotInstalled,
	SelfServiceSiteCreate,
	SelfServiceSiteCreationNotEnabled,
	PreCreationException,
	PostCreationException,
	NoUserInRootSite,
	Deserialization,
	WorkItemReconstruction,
	ReconnectFailure,
	NoContentDatabaseAvailable
}
