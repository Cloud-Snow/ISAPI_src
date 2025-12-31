using System;

namespace Microsoft.SharePoint.Client.Social;

[Flags]
public enum SocialThreadAttributes
{
	None = 0,
	IsDigest = 1,
	CanReply = 2,
	CanLock = 4,
	IsLocked = 8,
	ReplyLimitReached = 0x10
}
