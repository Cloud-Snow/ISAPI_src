using System;

namespace Microsoft.SharePoint.Client.Social;

[Flags]
public enum SocialPostAttributes
{
	None = 0,
	CanLike = 1,
	CanDelete = 2,
	UseAuthorImage = 4,
	UseSmallImage = 8,
	CanFollowUp = 0x10
}
