using System;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class ToolbarNewListItemDropdown : ToolbarDropdown
{
	private const string ListMenuTemplate = "TBNewListItemMenuTemplate";

	private const string ListNewItemUrl = "ListNewItemUrl";

	private const string ListNewFolderUrl = "ListNewFolderUrl";

	private const string ListNewItemMenu = "SmtToolbarDropdownNewItem";

	public ToolbarNewListItemDropdown()
	{
	}

	public ToolbarNewListItemDropdown(string id, string menuText, string title, string accessKey, string image, string imageAlt, string cssStyle, string width, bool displayState, bool enabledState, string nodeIdentity, string parentIdentity)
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
		dropdownMenu.MenuFormat = MenuFormat.ArrowAlwaysVisible;
		dropdownMenu.TemplateId = "TBNewListItemMenuTemplate";
		dropdownMenu.ID = CommonUtilities.GetUniqueControlId("SmtToolbarDropdownNewItem");
		dropdownMenu.HoverCellActiveCssClass = "ms-menubuttonactivehover";
		dropdownMenu.HoverCellInActiveCssClass = "ms-menubuttoninactivehover";
		dropdownMenu.InitializeControlIds(NamingContainer);
		dropdownMenu.AccessKey = AccessKey;
		Controls.Add(dropdownMenu);
		base.ChildControlsCreated = true;
	}

	protected override void SetupMenuItems()
	{
		base.SetupMenuItems();
		if (wssObject.Type == "SPFolder")
		{
			try
			{
				SPListItem item = wssObject.Folder.Item;
				if (item != null)
				{
					if (!item.DoesUserHavePermissions(SPBasePermissions.AddListItems))
					{
						dropdownMenu.HiddenMenuItemIds = "TBNewListItemNewFolder,TBNewListItemNewItem";
					}
				}
				else if (!wssObject.Folder.ParentListId.Equals(Guid.Empty) && !wssObject.Folder.ParentWeb.Lists[wssObject.Folder.ParentListId].DoesUserHavePermissions(SPBasePermissions.AddListItems))
				{
					dropdownMenu.HiddenMenuItemIds = "TBNewListItemNewFolder,TBNewListItemNewItem";
				}
			}
			catch (SPException)
			{
				dropdownMenu.HiddenMenuItemIds = "TBNewListItemNewItem";
			}
			dropdownMenu.TokenNamesAndValues.Add("ListNewItemUrl", SmtUrlGenerator.GetFolderNewItemLink(wssObject.Folder));
			dropdownMenu.TokenNamesAndValues.Add("ListNewFolderUrl", SmtUrlGenerator.GetFolderNewFolderLink(wssObject.Folder));
		}
		else
		{
			if (!wssObject.List.DoesUserHavePermissions(SPBasePermissions.AddListItems))
			{
				dropdownMenu.HiddenMenuItemIds = "TBNewListItemNewFolder,TBNewListItemNewItem";
			}
			dropdownMenu.TokenNamesAndValues.Add("ListNewItemUrl", SmtUrlGenerator.GetListNewItemLink(wssObject));
			dropdownMenu.TokenNamesAndValues.Add("ListNewFolderUrl", SmtUrlGenerator.GetListNewFolderLink(wssObject));
		}
	}
}
