using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialThreadAttributes", ServerTypeId = "D9BED612-F389-46C2-A8BF-73FD776DA9BB", ValueObject = true)]
[Flags]
public enum SPSocialThreadAttributes
{
	None = 0,
	IsDigest = 1,
	CanReply = 2,
	CanLock = 4,
	IsLocked = 8,
	ReplyLimitReached = 0x10
}
