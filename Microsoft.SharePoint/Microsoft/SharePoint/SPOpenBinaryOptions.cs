using System;

namespace Microsoft.SharePoint;

/// <summary>Provides values to pass when opening a binary stream file when using the <see cref="M:Microsoft.SharePoint.SPFile.OpenBinary(Microsoft.SharePoint.SPOpenBinaryOptions)" /> or <see cref="M:Microsoft.SharePoint.SPFile.OpenBinaryStream(Microsoft.SharePoint.SPOpenBinaryOptions)" /> methods.</summary>
[Flags]
public enum SPOpenBinaryOptions
{
	/// <summary>Provides no options on opening the binary file stream.</summary>
	None = 0,
	Unprotected = 2,
	/// <summary>Enables opening a binary stream file without running a virus scan when using the <see cref="M:Microsoft.SharePoint.SPFile.OpenBinary(Microsoft.SharePoint.SPOpenBinaryOptions)" /> or <see cref="M:Microsoft.SharePoint.SPFile.OpenBinaryStream(Microsoft.SharePoint.SPOpenBinaryOptions)" /> methods.</summary>
	SkipVirusScan = 4,
	MinimizeProcessing = 1
}
