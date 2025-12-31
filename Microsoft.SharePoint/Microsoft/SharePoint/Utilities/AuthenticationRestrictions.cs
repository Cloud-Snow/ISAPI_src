using System;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Specifies whether access is restricted to only authenticated users, only anonymous users, or is available to all users. </summary>
[Flags]
public enum AuthenticationRestrictions
{
	/// <summary>Access is available to all users.</summary>
	AllUsers = 0xFFFF,
	/// <summary>Access is available only to authenticated users.</summary>
	AuthenticatedUsersOnly = 1,
	/// <summary>Access is available only to anonymous users.</summary>
	AnonymousUsersOnly = 2
}
