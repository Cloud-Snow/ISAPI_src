using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedPostSecurityAttributes", ServerTypeId = "A51BA5DA-ABC1-41A4-8805-3F9A26DC083F", ValueObject = true)]
[Flags]
public enum SPMicrofeedPostSecurityAttributes
{
	None = 0,
	PersistToPrivateFolder = 1,
	SecurityTrimContentUrl = 2
}
