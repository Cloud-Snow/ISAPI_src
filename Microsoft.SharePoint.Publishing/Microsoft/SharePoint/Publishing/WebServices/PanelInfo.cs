namespace Microsoft.SharePoint.Publishing.WebServices;

/// <summary>Information about a the required tool panel in SharePoint Designer</summary>
public struct PanelInfo
{
	/// <summary>Display name for the panel</summary>
	public string displayName;

	/// <summary>A unique identifier for the control list this panel contains</summary>
	public string controlListId;

	/// <summary>A 0 indexed identifier for the type of panel. The maxium number is currently limited to 9.</summary>
	public int panelTypeIdentifier;
}
