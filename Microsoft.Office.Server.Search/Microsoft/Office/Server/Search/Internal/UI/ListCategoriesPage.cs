using System;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ListCategoriesPage : SchemaToolbarAdminPageBase, Microsoft.Office.Server.Search.Internal.UI.IListCategoriesPage, IPostBackEventHandler
{
	protected SPGridView ListCategoriesProperties;

	protected SPGridViewPager Pager;

	protected MenuItemTemplate editCategoryMenuItem;

	protected Label pageLevelErrorLabel;

	private Microsoft.Office.Server.Search.Internal.UI.ListCategoriesPageHelper helper;

	Microsoft.Office.Server.Search.Administration.SchemaManager Microsoft.Office.Server.Search.Internal.UI.IListCategoriesPage.SchemaMgr => SchemaManager;

	SPGridView Microsoft.Office.Server.Search.Internal.UI.IListCategoriesPage.ListCategoriesProperties => ListCategoriesProperties;

	MenuItemTemplate Microsoft.Office.Server.Search.Internal.UI.IListCategoriesPage.EditCategoryMenuItem
	{
		get
		{
			return editCategoryMenuItem;
		}
		set
		{
			editCategoryMenuItem = value;
		}
	}

	SPGridViewPager Microsoft.Office.Server.Search.Internal.UI.IListCategoriesPage.Pager => Pager;

	ToolBar Microsoft.Office.Server.Search.Internal.UI.IListCategoriesPage.LinksToolBar => LinksToolBar;

	Label Microsoft.Office.Server.Search.Internal.UI.IListCategoriesPage.PageLevelErrorLabel
	{
		get
		{
			return pageLevelErrorLabel;
		}
		set
		{
			pageLevelErrorLabel = value;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		helper = new Microsoft.Office.Server.Search.Internal.UI.ListCategoriesPageHelper(this, base.FormatPageUrl, _PageLevel);
		helper.OnLoad();
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		helper.OnPreRender(this);
		SetActiveToolbar(Microsoft.Office.Server.Search.Administration.SchemaUtilities.SchemaPageType.CrawledPropertyCategories);
		string text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Schema_Categories_Label));
		pageHeader.Text = text;
		pageTitle.Text = text;
		ApplyReadOnlyModePolicy();
	}

	private void ApplyReadOnlyModePolicy()
	{
		editCategoryMenuItem.ImageUrl = LayoutsPageBase.MakeImageUrl("blank.gif");
		editCategoryMenuItem.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CategoryList_Menu_ViewCategory_Text);
		editCategoryMenuItem.Title = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CategoryList_Menu_ViewCategory_Text);
	}

	public void RaisePostBackEvent(string eventArgument)
	{
		helper.RaisePostBackEvent(eventArgument);
	}
}
