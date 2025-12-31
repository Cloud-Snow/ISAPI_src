using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "99FB70D2-7B65-4778-AA1E-2DA4DCFFDBF2")]
public enum FollowResultType
{
	Unknown,
	Followed,
	Refollowed,
	HitFollowLimit,
	Failed
}
