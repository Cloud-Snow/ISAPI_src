using System;

namespace Microsoft.Office.Server.UserProfiles;

[Flags]
internal enum SyncType
{
	WssSync = 1,
	LanguageAndRegion = 2
}
