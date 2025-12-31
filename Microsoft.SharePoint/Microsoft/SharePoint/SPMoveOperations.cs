using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies criteria for how to move files.</summary>
[ClientCallableType(Name = "MoveOperations")]
[Flags]
[SubsetCallableType]
public enum SPMoveOperations
{
	/// <summary>No move operation specified.</summary>
	None = 0,
	/// <summary>Overwrite a file with the same name if it exists.</summary>
	Overwrite = 1,
	/// <summary>Complete the move operation even if supporting files are separated from the file.</summary>
	AllowBrokenThickets = 8,
	BypassApprovePermission = 0x40
}
