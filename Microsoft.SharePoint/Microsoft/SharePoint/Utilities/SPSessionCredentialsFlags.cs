using System;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Specifies whether the SharePoint session requires authentication.</summary>
[Flags]
public enum SPSessionCredentialsFlags : byte
{
	/// <summary>The session does not require authentication.</summary>
	None = 0,
	/// <summary>The session requires authentication.</summary>
	RequireAuthentication = 1
}
