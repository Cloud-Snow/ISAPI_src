using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialStatusCode", ServerTypeId = "81389DD0-1336-4097-9FB9-037F9AEBB202", ValueObject = true)]
public enum SPSocialStatusCode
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
