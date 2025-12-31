using System;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the enumeration of flags that are used to specify which type of profile to search when using <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileSearchManager" />.</summary>
[Flags]
public enum ProfileSearchFlags
{
	/// <summary>Specifies the flag that represents a <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> search.</summary>
	User = 1,
	/// <summary>Specifies the flag that represents an <see cref="T:Microsoft.Office.Server.UserProfiles.OrganizationProfile" /> search.</summary>
	[Obsolete("This enum value is no longer supported.")]
	Organization = 2,
	/// <summary>Specifies the flag that represents a <see cref="T:Microsoft.Office.Server.UserProfiles.MemberGroup" /> search.</summary>
	MemberGroup = 4
}
