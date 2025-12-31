using System;

namespace Microsoft.SharePoint.Administration.SPOnlineProvisioning;

[Flags]
public enum DNSSettings
{
	None = 0,
	CoreSites = 1,
	VanityDomains = 2,
	AppsDomain = 4
}
