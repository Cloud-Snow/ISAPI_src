using System;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Specifies the page mode required to view items.</summary>
[Flags]
public enum PageModes
{
	/// <summary>The page mode is "All."</summary>
	All = 0xFFFF,
	/// <summary>The page mode is "Normal."</summary>
	Normal = 1,
	/// <summary>The page mode is "Design."</summary>
	Design = 2
}
