using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Provides an interface that encapsulates the build versioning used in the upgrade.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IBuildVersioned
{
	/// <summary>Gets or sets the build version used in upgrade.</summary>
	/// <returns>A System.Version object that represents the build version.</returns>
	Version BuildVersion { get; set; }

	/// <summary>Gets the build version used within the context of a clean installation.</summary>
	/// <returns>A System.Version object representing the build version.</returns>
	Version TargetBuildVersion { get; }

	/// <summary>Gets the minimum build number that upgrade will support.</summary>
	/// <returns>A System.Version object that represents the build number.</returns>
	Version MinSupportedBuildVersion { get; }
}
