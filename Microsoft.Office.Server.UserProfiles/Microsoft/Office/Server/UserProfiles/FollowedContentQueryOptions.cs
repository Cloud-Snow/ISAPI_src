using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "E1210C6A-4465-4184-9ADF-A2576FF54B5B")]
public enum FollowedContentQueryOptions
{
	Unset = 0,
	Sites = 1,
	Documents = 2,
	Hidden = 4,
	NonFeed = 8,
	DefaultOptions = 15,
	All = 255
}
