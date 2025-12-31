using System;

namespace Microsoft.SharePoint.Client.UserProfiles;

[Flags]
public enum PersonalSiteCapabilities
{
	None = 0,
	Profile = 1,
	Social = 2,
	Storage = 4,
	MyTasksDashboard = 8,
	Education = 0x10,
	Guest = 0x20
}
