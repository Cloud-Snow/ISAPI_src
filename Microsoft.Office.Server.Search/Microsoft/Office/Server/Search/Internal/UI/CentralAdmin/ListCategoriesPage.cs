using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI.CentralAdmin;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ListCategoriesPage : SchemaToolbarAdminPageBase, Microsoft.Office.Server.Search.Internal.UI.IListCategoriesPage, IPostBackEventHandler
{
	protected SPGridView ListCategoriesProperties;

	protected MenuItemTemplate editCategoryMenuItem;

	protected SPGridViewPager Pager;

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
		helper = new Microsoft.Office.Server.Search.Internal.UI.ListCategoriesPageHelper(this, base.FormatPageUrl, SchemaAdminPageBase.RequestLevel);
		helper.OnLoad();
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		helper.OnPreRender(this);
		SetActiveToolbar(Microsoft.Office.Server.Search.Administration.SchemaUtilities.SchemaPageType.CrawledPropertyCategories);
		string text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Schema_Categories_PageTitle), new object[1] { base.CurrentSearchApplication.Name }));
		pageHeader.Text = text;
		pageTitle.Text = text;
	}

	public void RaisePostBackEvent(string eventArgument)
	{
		helper.RaisePostBackEvent(eventArgument);
	}
}
