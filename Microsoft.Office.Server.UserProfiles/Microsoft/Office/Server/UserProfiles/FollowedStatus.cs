using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "5077C14B-6061-49E0-A52D-6471ABE8DBDA")]
public enum FollowedStatus
{
	Followed,
	NotFollowed,
	NotFollowable
}
