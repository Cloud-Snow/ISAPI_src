using System;

namespace Microsoft.Office.Server.UserProfiles;

[Flags]
internal enum MemberGroupFlag : long
{
	SYSTEM_CREATED = 1L,
	GLOBAL_SCOPE = 2L,
	LOCAL_SCOPE = 4L,
	UNIVERSAL_SCOPE = 8L,
	APP_BASIC = 0x10L,
	APP_QUERY = 0x20L,
	SECURITY_GROUP = 0x80000000L
}
