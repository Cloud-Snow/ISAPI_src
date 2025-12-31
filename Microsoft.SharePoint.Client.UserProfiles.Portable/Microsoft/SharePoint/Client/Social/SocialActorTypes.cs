using System;

namespace Microsoft.SharePoint.Client.Social;

[Flags]
public enum SocialActorTypes
{
	None = 0,
	Users = 1,
	Documents = 2,
	Sites = 4,
	Tags = 8,
	ExcludeContentWithoutFeeds = 0x10000000,
	All = 0xF
}
