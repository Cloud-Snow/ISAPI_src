using System;

namespace Microsoft.Office.Server.UserProfiles;

[Flags]
public enum PeopleDataTypes
{
	None = 0,
	Following = 1,
	Followers = 2,
	FollowSuggestions = 4,
	FollowingCount = 8,
	IsFollowing = 0x10,
	IsFollowingAndFollowed = 0x20
}
