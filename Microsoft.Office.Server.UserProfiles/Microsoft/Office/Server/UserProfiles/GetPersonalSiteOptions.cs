using System;

namespace Microsoft.Office.Server.UserProfiles;

[Flags]
internal enum GetPersonalSiteOptions
{
	None = 0,
	NoRootWebLoad = 1
}
