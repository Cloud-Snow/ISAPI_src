namespace Microsoft.SharePoint.Meetings;

/// <summary>Identifiers for custom toolpanes created for the meeting workspace.</summary>
public enum MtgToolPaneState
{
	/// <summary>ToolPane for adding a new list to the meetings workspace.</summary>
	MtgAddList,
	/// <summary>ToolPane for adding a new web part page to the meetings workspace.</summary>
	MtgAddPage,
	/// <summary>ToolPane for reordering pages in a meetings workspace.</summary>
	MtgReorderPage,
	/// <summary>ToolPane for deleting pages in a meetings workspace.</summary>
	MtgDeletePage,
	/// <summary>ToolPane for changing the layout of a page in the meetings workspace.</summary>
	MtgChangePageLayout,
	/// <summary>ToolPane for changing the page properties.</summary>
	MtgPageSettings
}
