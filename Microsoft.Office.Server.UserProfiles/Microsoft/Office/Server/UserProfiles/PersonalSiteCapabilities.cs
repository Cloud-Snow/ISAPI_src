using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "CADD6261-E63B-4925-A0BB-F2717784F84B")]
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
