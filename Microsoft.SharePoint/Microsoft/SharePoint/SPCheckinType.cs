using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the type of check in for a file.</summary>
[ClientCallableType(Name = "CheckinType")]
[SubsetCallableType]
public enum SPCheckinType
{
	/// <summary>Incremented as a minor version. Value=0.</summary>
	MinorCheckIn,
	/// <summary>Incremented as a major version. Value=1. </summary>
	MajorCheckIn,
	/// <summary>Overwrite the file. Value=2.</summary>
	OverwriteCheckIn
}
