using System;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class ToolbarAssetPickerActions : ToolbarDropdown
{
	private const string ViewItemMenuItemId = "APDMenuViewItem";

	private const string ViewPropsMenuItemId = "APDMenuViewProps";

	private const string ToolbarDropdownAPDActions = "ApdToolbarDropdownActions";

	private const string ToolbarDropdownAPDMenuTemplateId = "APDListItemMenuTemplate";

	private bool includeItemActions = true;

	public bool IncludeItemActions
	{
		get
		{
			return includeItemActions;
		}
		set
		{
			includeItemActions = value;
		}
	}

	public ToolbarAssetPickerActions(string id, string menuText, string title, string accessKey, string image, string imageAlt, string cssStyle, string width, bool displayState, bool enabledState, string nodeIdentity, string parentIdentity)
		: base(id, menuText, title, accessKey, image, imageAlt, cssStyle, width, displayState, enabledState, nodeIdentity, parentIdentity)
	{
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		EnsureChildControls();
	}

	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		dropdownMenu = new Menu(base.Title);
		if (string.IsNullOrEmpty(base.MenuToolTip))
		{
			dropdownMenu.ToolTip = Resources.GetString("AssetPickerDialogOpenActionsToolTip");
		}
		else
		{
			dropdownMenu.ToolTip = base.MenuToolTip;
		}
		dropdownMenu.ID = "ApdToolbarDropdownActions";
		string uniqueControlId = CommonUtilities.GetUniqueControlId("ApdToolbarDropdownActions");
		dropdownMenu.ClientIdOverride = uniqueControlId;
		dropdownMenu.AlignmentElementOverrideClientId = uniqueControlId + "_t";
		dropdownMenu.TemplateId = "APDListItemMenuTemplate";
		Controls.Add(dropdownMenu);
		dropdownMenu.MenuFormat = MenuFormat.ArrowAlwaysVisible;
		dropdownMenu.HoverCellActiveCssClass = "ms-menubuttonactivehover";
		dropdownMenu.HoverCellInActiveCssClass = "ms-menubuttoninactivehover";
		wssObject = ObjectSerializer.GetObjectSerializer(nodeIdentity);
		if (!IncludeItemActions)
		{
			dropdownMenu.HiddenMenuItemIds = "APDMenuViewItem" + Menu.AttributeListDelimiterAsString + "APDMenuViewProps";
		}
		dropdownMenu.InitializeControlIds(NamingContainer);
	}
}
