namespace Microsoft.SharePoint;

/// <summary>Specifies whether an audited event occurred programmatically or as a result of user action through the Windows SharePoint Services 3.0 UI. </summary>
public enum SPAuditEventSource
{
	/// <summary>An audited event raised by user action. </summary>
	SharePoint,
	/// <summary>A programmatically raised audited event.</summary>
	ObjectModel
}
