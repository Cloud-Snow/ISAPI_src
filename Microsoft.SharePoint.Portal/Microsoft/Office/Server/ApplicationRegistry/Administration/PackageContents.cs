using System;

namespace Microsoft.Office.Server.ApplicationRegistry.Administration;

/// <summary>Represents the type of information that needs to be imported into the metadata repository or read from XML.</summary>
[Flags]
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
public enum PackageContents
{
	/// <summary>Represents the base XML file.</summary>
	Model = 1,
	/// <summary>Represents localized display names and other localization-specific information in the metadata. When you need metadata for different localized languages, you can simply create and import a Localized Names XML file on top of your model XML file.</summary>
	LocalizedNames = 2,
	/// <summary>Represents access control lists (ACLs).</summary>
	Permissions = 4,
	/// <summary>Represents properties.</summary>
	Properties = 8
}
