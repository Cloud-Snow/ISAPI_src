namespace Microsoft.SharePoint.Client.Social;

public enum SocialStatusCode
{
	OK,
	InvalidRequest,
	AccessDenied,
	ItemNotFound,
	InvalidOperation,
	ItemNotModified,
	InternalError,
	CacheReadError,
	CacheUpdateError,
	PersonalSiteNotFound,
	FailedToCreatePersonalSite,
	NotAuthorizedToCreatePersonalSite,
	CannotCreatePersonalSite,
	LimitReached,
	AttachmentError,
	PartialData,
	FeatureDisabled,
	StorageQuotaExceeded,
	DatabaseError
}
