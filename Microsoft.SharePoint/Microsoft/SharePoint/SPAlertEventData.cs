using System;

namespace Microsoft.SharePoint;

/// <summary>Provides information about an alert event.</summary>
public struct SPAlertEventData
{
	public string eventXml;

	public string formattedEvent;

	/// <summary>Indicates the type of alert event that occurred.</summary>
	public int eventType;

	/// <summary>Indicates the time at which the alert event occurred.</summary>
	public DateTime eventTime;

	/// <summary>Contains an integer that identifies the item that is the source of the alert.</summary>
	public int itemId;

	/// <summary>Indicates the absolute URL of the item that is the source of the alert.</summary>
	public string itemFullUrl;

	/// <summary>Specifies the name of the user who modified the item that is the source of the alert.</summary>
	public string modifiedBy;
}
