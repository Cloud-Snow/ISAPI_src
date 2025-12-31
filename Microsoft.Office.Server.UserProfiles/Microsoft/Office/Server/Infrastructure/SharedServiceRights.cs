using System;

namespace Microsoft.Office.Server.Infrastructure;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Flags]
[Obsolete("This enum is obsolete.")]
[Serializable]
public enum SharedServiceRights : ulong
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	None = 0uL,
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	UsePersonalFeatures = 1uL,
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	CreatePersonalSite = 2uL,
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	ManageUserProfiles = 4uL,
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	ManageAudiences = 8uL,
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	SetPermissions = 0x10uL,
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	ManageAnalytics = 0x20uL,
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	All = 0x3FuL
}
