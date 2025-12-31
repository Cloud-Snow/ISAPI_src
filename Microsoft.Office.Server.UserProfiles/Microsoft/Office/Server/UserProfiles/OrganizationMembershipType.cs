using System;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>An enumeration of all the membership types for an organization.</summary>
[Flags]
[Obsolete("This enum is no longer supported.")]
public enum OrganizationMembershipType
{
	/// <summary />
	Member = 1,
	/// <summary />
	Leader = 2
}
