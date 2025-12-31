namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Defines the settings for the <see cref="P:Microsoft.SharePoint.WebPartPages.ListViewWebPart.ViewType" /> property of the <see cref="T:Microsoft.SharePoint.WebPartPages.ListViewWebPart" /> class.</summary>
public enum ViewType
{
	/// <summary>View is undefined.</summary>
	None,
	/// <summary>Display as a client ActiveX control. </summary>
	Grid,
	/// <summary>Display as a server HTML view.</summary>
	Html,
	/// <summary>Display as a graphical summary.</summary>
	Chart,
	Calendar,
	Gantt
}
