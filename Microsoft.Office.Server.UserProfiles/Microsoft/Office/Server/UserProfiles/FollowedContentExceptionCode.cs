using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "0D79BC7A-4C94-4769-B70D-56C2E758B364")]
public enum FollowedContentExceptionCode
{
	ItemAlreadyExists = 3,
	ItemDoesNotExist,
	InvalidQueryString,
	InvalidSubtypeValue,
	UnsupportedItemType,
	FollowLimitReached,
	UntrustedSource,
	UnsupportedSite,
	InternalError,
	ItemNotFound
}
