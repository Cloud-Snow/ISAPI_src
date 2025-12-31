using System;

namespace Microsoft.SharePoint.Client.Social;

[Flags]
public enum SocialFeedAttributes
{
	None = 0,
	MoreThreadsAvailable = 1,
	ValidTimeRange = 2,
	MovedToYammer = 4
}
