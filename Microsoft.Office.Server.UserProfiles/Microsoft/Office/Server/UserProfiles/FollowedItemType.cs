using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "13E8C379-A9EC-46A3-BEC7-3ABFF197E4EB")]
public enum FollowedItemType
{
	Unknown,
	Document,
	Site,
	All
}
