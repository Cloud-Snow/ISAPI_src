using System;
using System.Text;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class ToolbarSiteDropdown : ToolbarDropdown
{
	private const string SiteMenuTemplate = "TBSiteMenuTemplate";

	private const string SiteNewSiteUrl = "SiteNewSiteUrl";

	private const string SiteNewPageUrl = "SiteNewPageUrl";

	private const string SiteNewListUrl = "SiteNewListUrl";

	private const string CancelSourceParam = "CancelSourceParam";

	public ToolbarSiteDropdown()
	{
	}

	public ToolbarSiteDropdown(string id, string menuText, string title, string accessKey, string image, string imageAlt, string cssStyle, string width, bool displayState, bool enabledState, string nodeIdentity, string parentIdentity)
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
		dropdownMenu.ID = CommonUtilities.GetUniqueControlId("SmtToolbarDropdownNew");
		Controls.Add(dropdownMenu);
		string uniqueControlId = CommonUtilities.GetUniqueControlId("SmtToolbarDropdownNew");
		dropdownMenu.ClientIdOverride = uniqueControlId;
		dropdownMenu.AlignmentElementOverrideClientId = uniqueControlId + "_t";
		dropdownMenu.AccessKey = AccessKey;
		dropdownMenu.MenuFormat = MenuFormat.ArrowAlwaysVisible;
		dropdownMenu.HoverCellActiveCssClass = "ms-menubuttonactivehover";
		dropdownMenu.HoverCellInActiveCssClass = "ms-menubuttoninactivehover";
		dropdownMenu.TemplateId = "TBSiteMenuTemplate";
		dropdownMenu.InitializeControlIds(NamingContainer);
		base.ChildControlsCreated = true;
	}

	protected override void SetupMenuItems()
	{
		base.SetupMenuItems();
		SPWeb web = wssObject.Web;
		StringBuilder stringBuilder = new StringBuilder();
		if (!wssObject.Type.Equals("Area") || !web.DoesUserHavePermissions(SPBasePermissions.AddListItems | SPBasePermissions.ManageLists))
		{
			stringBuilder.Append("TBSiteNewPage,");
		}
		if (!web.DoesUserHavePermissions(SPBasePermissions.ManageLists))
		{
			stringBuilder.Append("TBSiteNewList,");
		}
		if (!web.DoesUserHavePermissions(SPBasePermissions.ManageSubwebs))
		{
			stringBuilder.Append("TBSiteNewSite,");
		}
		string value = "&" + SmtContextManager.ConvertSourceToCancelSource(base.SourceParameter);
		dropdownMenu.TokenNamesAndValues.Add("CancelSourceParam", value);
		dropdownMenu.TokenNamesAndValues.Add("SiteNewSiteUrl", SPHttpUtility.HtmlUrlAttributeEncode(SmtUrlGenerator.GetCreateSiteLink(web)));
		dropdownMenu.TokenNamesAndValues.Add("SiteNewPageUrl", SPHttpUtility.HtmlUrlAttributeEncode(SmtUrlGenerator.GetCreatePublishingWebNewPageLink(web.ServerRelativeUrl)));
		dropdownMenu.TokenNamesAndValues.Add("SiteNewListUrl", SPHttpUtility.HtmlUrlAttributeEncode(SmtUrlGenerator.GetCreateListLink(web)));
		if (stringBuilder.Length > 0)
		{
			dropdownMenu.HiddenMenuItemIds = stringBuilder.ToString().TrimEnd(",".ToCharArray());
		}
	}
}
