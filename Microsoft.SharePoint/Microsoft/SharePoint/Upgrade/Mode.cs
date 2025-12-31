using System;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Specifies the type of an upgrade.</summary>
public enum Mode
{
	/// <summary>Version-to-version in-place upgrade. </summary>
	InPlace = 0,
	/// <summary>Version-to-version gradual upgrade.</summary>
	[Obsolete("Gradual Upgrade is not supported in the current version of SharePoint.")]
	SideBySide = 1,
	/// <summary>No upgrade is performed.</summary>
	None = int.MaxValue
}
