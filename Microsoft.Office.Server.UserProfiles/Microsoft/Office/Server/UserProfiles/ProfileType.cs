using System;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the enumeration that defines the profile type.</summary>
public enum ProfileType
{
	/// <summary>Specifies the User profile type.</summary>
	User = 1,
	/// <summary>Specifies the Organization profile type.</summary>
	[Obsolete("This enum value is no longer supported.")]
	Organization,
	/// <summary>Specifies the MemberGroup profile type.</summary>
	Group
}
