using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialFeedAttributes", ServerTypeId = "E1DD52EF-8E2D-4104-BDE2-03D35241CFBC", ValueObject = true)]
[Flags]
public enum SPSocialFeedAttributes
{
	None = 0,
	MoreThreadsAvailable = 1,
	ValidTimeRange = 2,
	MovedToYammer = 4
}
