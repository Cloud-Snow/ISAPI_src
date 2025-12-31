using System;

namespace Microsoft.SharePoint.Client.UserProfiles;

[Flags]
public enum ObjectTypes
{
	None = 0,
	SingleValueProperty = 1,
	MultiValueProperty = 2,
	Anniversary = 4,
	DLMembership = 8,
	SiteMembership = 0x10,
	QuickLink = 0x20,
	Colleague = 0x40,
	PersonalizationSite = 0x80,
	UserProfile = 0x100,
	WebLog = 0x200,
	Custom = 0x400,
	OrganizationProfile = 0x800,
	OrganizationMembership = 0x1000,
	All = 0x1FFF
}
