using System;

namespace Microsoft.Office.Server.Administration;

[Flags]
internal enum UserProfileApplicationAdminRights : ulong
{
	None = 0uL,
	ManageProfiles = 1uL,
	ManageAudiences = 2uL,
	ManagePermissions = 4uL,
	CrawlPeopleData = 8uL,
	ManageSocialData = 0x10uL,
	ManageTenants = 0x20uL,
	All = 0x3FuL
}
