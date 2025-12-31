using System;

namespace Microsoft.SharePoint.Administration;

/// <summary>Defines the base permissions (see <see cref="T:Microsoft.SharePoint.SPBasePermissions" />) for the read and write permissions that are applied through policies to a SharePoint Web application.</summary>
[Flags]
public enum SPPolicyPermissions : ulong
{
	/// <summary>Specifies the following base permissions: ViewListItems, OpenItems, ViewVersions, Open, ViewPages, ViewUsageData, BrowseDirectories, BrowseUserInfo, ViewFormPages, UseClientIntegration, UseRemoteAPIs, EnumeratePermissions.</summary>
	Read = 0x400000300C231061uL,
	/// <summary>Specifies the FullMask base permission and all base permissions that are implemented through SPPolicyPermissions.Read.</summary>
	Write = 0x3FFFFFCFF3DCEF9EuL
}
