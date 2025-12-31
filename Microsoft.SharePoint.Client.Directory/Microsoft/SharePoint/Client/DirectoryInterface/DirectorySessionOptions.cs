using System;

namespace Microsoft.SharePoint.Client.DirectoryInterface;

[Flags]
public enum DirectorySessionOptions
{
	None = 0,
	AsyncGroupOperation = 1,
	SynchronousNotifyOperation = 2,
	DisableReadFromCache = 0x100,
	DisableSaveToCache = 0x200,
	DisableCache = 0x300,
	ForceAppOnlyAuthentication = 0x400
}
