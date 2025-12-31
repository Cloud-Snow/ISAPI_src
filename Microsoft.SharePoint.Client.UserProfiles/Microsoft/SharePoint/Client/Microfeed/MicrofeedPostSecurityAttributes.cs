using System;

namespace Microsoft.SharePoint.Client.Microfeed;

[Flags]
public enum MicrofeedPostSecurityAttributes
{
	None = 0,
	PersistToPrivateFolder = 1,
	SecurityTrimContentUrl = 2
}
