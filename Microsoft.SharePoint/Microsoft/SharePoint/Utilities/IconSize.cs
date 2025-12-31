using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Specifies the default icon size.</summary>
[ClientCallableType]
[SubsetCallableType]
public enum IconSize
{
	/// <summary>The default icon size is 16 x 16 pixels.</summary>
	Size16,
	/// <summary>The default icon size is 32 x 32 pixels.</summary>
	Size32,
	Size256
}
