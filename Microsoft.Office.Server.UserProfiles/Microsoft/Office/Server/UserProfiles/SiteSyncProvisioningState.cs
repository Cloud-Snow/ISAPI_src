namespace Microsoft.Office.Server.UserProfiles;

internal enum SiteSyncProvisioningState
{
	Created,
	RetryableException,
	NonRetryableException,
	Creating,
	NoDatabaseAvailable,
	ThresholdReached,
	NoSiteMaster,
	NoWorkItemFound,
	NamingConflict
}
