using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>The SPAlertFrequency enumeration specifies the time interval for sending an alert about changes to a specific list, list item, document library, or document.</summary>
[SubsetCallableType]
public enum SPAlertFrequency
{
	/// <summary>Send immediately when the list or list item changes. </summary>
	Immediate,
	/// <summary>Send daily.</summary>
	Daily,
	/// <summary>Send weekly.</summary>
	Weekly
}
