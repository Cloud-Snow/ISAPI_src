using System;

namespace Microsoft.Office.Server.Administration;

[Flags]
internal enum UserProfileApplicationUserRights : ulong
{
	None = 0uL,
	UsePersonalFeatures = 1uL,
	CreatePersonalSite = 2uL,
	UseSocialFeatures = 4uL,
	UseMicrobloggingAndFollowing = 8uL,
	All = 0xFuL
}
