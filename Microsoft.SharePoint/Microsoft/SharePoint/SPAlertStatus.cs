using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the status of an alert.</summary>
[SubsetCallableType]
public enum SPAlertStatus
{
	/// <summary>The alert is implemented.</summary>
	On,
	/// <summary>The alert is not implemented.</summary>
	Off,
	/// <summary>The alert is not functional.</summary>
	Error
}
