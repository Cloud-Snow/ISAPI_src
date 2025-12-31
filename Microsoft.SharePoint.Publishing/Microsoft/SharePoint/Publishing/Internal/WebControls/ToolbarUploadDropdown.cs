using System;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class ToolbarUploadDropdown : ToolbarDropdown
{
	private const string ListMenuTemplate = "TBDocLibMenuTemplate";

	private const string ListNewItemUrl = "ListNewItemUrl";

	private const string ListNewFolderUrl = "ListNewFolderUrl";

	private const string ListNewPageUrl = "ListNewPageUrl";

	public ToolbarUploadDropdown()
	{
	}

	public ToolbarUploadDropdown(string id, string menuText, string title, string accessKey, string image, string imageAlt, string cssStyle, string width, bool displayState, bool enabledState, string nodeIdentity, string parentIdentity)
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
		Controls.Add(dropdownMenu);
		dropdownMenu.MenuFormat = MenuFormat.ArrowAlwaysVisible;
		dropdownMenu.TemplateId = "TBDocLibMenuTemplate";
		dropdownMenu.ID = CommonUtilities.GetUniqueControlId("SmtToolbarDropdownUpload");
		string uniqueControlId = CommonUtilities.GetUniqueControlId("SmtToolbarDropdownUpload");
		dropdownMenu.ClientIdOverride = uniqueControlId;
		dropdownMenu.AlignmentElementOverrideClientId = uniqueControlId + "_t";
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
		if (!wssObject.DoesUserHaveAddItemPerms)
		{
			dropdownMenu.HiddenMenuItemIds = "TBDocLibNewFolder,TBDocLibNewItem,TBDocLibNewPage";
			dropdownMenu.Enabled = false;
		}
		else if (wssObject.Type == "SPFolder")
		{
			if (SmtUrlGenerator.IsPagesList(wssObject.List))
			{
				string value = "&" + SmtContextManager.ConvertSourceToCancelSource(base.SourceParameter);
				dropdownMenu.TokenNamesAndValues.Add("CancelSourceParam", value);
				dropdownMenu.TokenNamesAndValues.Add("ListNewPageUrl", SPHttpUtility.UrlPathEncode(SmtUrlGenerator.GetFolderNewPublishingPageLink(wssObject.Folder, wssObject.List.ParentWeb.ServerRelativeUrl), allowHashParameter: false));
				dropdownMenu.TokenNamesAndValues.Add("ListNewFolderUrl", SPHttpUtility.UrlPathEncode(SmtUrlGenerator.GetFolderNewFolderLink(wssObject.Folder), allowHashParameter: false));
				dropdownMenu.HiddenMenuItemIds = "TBDocLibNewItem";
			}
			else
			{
				dropdownMenu.TokenNamesAndValues.Add("ListNewItemUrl", SPHttpUtility.UrlPathEncode(SmtUrlGenerator.GetFolderNewItemLink(wssObject.Folder), allowHashParameter: false));
				dropdownMenu.TokenNamesAndValues.Add("ListNewFolderUrl", SPHttpUtility.UrlPathEncode(SmtUrlGenerator.GetFolderNewFolderLink(wssObject.Folder), allowHashParameter: false));
				dropdownMenu.HiddenMenuItemIds = "TBDocLibNewPage";
			}
		}
		else if (SmtUrlGenerator.IsPagesList(wssObject.List))
		{
			string value2 = "&" + SmtContextManager.ConvertSourceToCancelSource(base.SourceParameter);
			dropdownMenu.TokenNamesAndValues.Add("CancelSourceParam", value2);
			dropdownMenu.TokenNamesAndValues.Add("ListNewPageUrl", SPHttpUtility.UrlPathEncode(SmtUrlGenerator.GetCreatePublishingWebNewPageLink(wssObject.List.ParentWeb.ServerRelativeUrl), allowHashParameter: false));
			if (wssObject.List.EnableFolderCreation)
			{
				dropdownMenu.TokenNamesAndValues.Add("ListNewFolderUrl", SPHttpUtility.UrlPathEncode(SmtUrlGenerator.GetListNewFolderLink(wssObject), allowHashParameter: false));
				dropdownMenu.HiddenMenuItemIds = "TBDocLibNewItem";
			}
			else
			{
				dropdownMenu.HiddenMenuItemIds = "TBDocLibNewFolder,TBDocLibNewItem";
			}
		}
		else
		{
			dropdownMenu.TokenNamesAndValues.Add("ListNewItemUrl", SPHttpUtility.UrlPathEncode(SmtUrlGenerator.GetListNewItemLink(wssObject), allowHashParameter: false));
			dropdownMenu.TokenNamesAndValues.Add("ListNewFolderUrl", SPHttpUtility.UrlPathEncode(SmtUrlGenerator.GetListNewFolderLink(wssObject), allowHashParameter: false));
			dropdownMenu.HiddenMenuItemIds = "TBDocLibNewPage";
		}
	}
}
