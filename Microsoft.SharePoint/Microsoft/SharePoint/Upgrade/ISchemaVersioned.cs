using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Provides an interface that encapsulates schema versioning.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ISchemaVersioned
{
	/// <summary>Gets or sets the version of the schema.</summary>
	/// <returns>A System.Version object that represents the schema version.</returns>
	Version SchemaVersion { get; set; }

	/// <summary>Gets the schema version that is used within the context of a clean installation.</summary>
	/// <returns>A System.Version object representing the schema version.</returns>
	Version TargetSchemaVersion { get; }
}
