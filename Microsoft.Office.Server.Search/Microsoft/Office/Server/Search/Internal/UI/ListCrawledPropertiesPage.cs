using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ListCrawledPropertiesPage : SchemaToolbarAdminPageBase, Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage, IPostBackEventHandler
{
	protected TextBox crawledPropertyTextBox;

	protected DropDownList categoryDropDownList;

	protected CheckBox displayFullName;

	protected ImageButton btnDefaults;

	protected SPGridView listCrawledProperties;

	protected Label propertyCount;

	protected Label pageLevelErrorLabel;

	protected SPGridViewPager Pager;

	protected MenuItemTemplate editMapPropertyMenuItem;

	protected MenuItemTemplate promotePropertyMenuItem;

	private Microsoft.Office.Server.Search.Internal.UI.ListCrawledPropertiesPageHelper helper;

	Microsoft.Office.Server.Search.Administration.SchemaManager Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.SchemaMgr => SchemaManager;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.CrawledPropertyTextBox => crawledPropertyTextBox;

	DropDownList Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.CategoryDropDownList => categoryDropDownList;

	CheckBox Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.DisplayFullName => displayFullName;

	SPGridView Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.ListCrawledProperties => listCrawledProperties;

	ToolBar Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.LinksToolBar => LinksToolBar;

	MenuItemTemplate Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.EditMapPropertyMenuItem
	{
		get
		{
			return editMapPropertyMenuItem;
		}
		set
		{
			editMapPropertyMenuItem = value;
		}
	}

	MenuItemTemplate Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.PromotePropertyMenuItem
	{
		get
		{
			return promotePropertyMenuItem;
		}
		set
		{
			promotePropertyMenuItem = value;
		}
	}

	SPGridViewPager Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.Pager => Pager;

	Label Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.PropertyCount => propertyCount;

	Label Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.PageLevelErrorLabel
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

	string Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.CategoryName
	{
		get
		{
			return ViewState["CategoryName"] as string;
		}
		set
		{
			ViewState["CategoryName"] = value;
		}
	}

	string Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.SearchText
	{
		get
		{
			return ViewState["SearchText"] as string;
		}
		set
		{
			ViewState["SearchText"] = value;
		}
	}

	ImageButton Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.BtnDefaults => btnDefaults;

	string Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.SecondPropertyName
	{
		get
		{
			return ViewState["SecondPropertyName"] as string;
		}
		set
		{
			ViewState["SecondPropertyName"] = value;
		}
	}

	Guid Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.SecondPropset
	{
		get
		{
			if (ViewState["SecondPropset"] != null)
			{
				return (Guid)ViewState["SecondPropset"];
			}
			return Guid.Empty;
		}
		set
		{
			ViewState["SecondPropset"] = value;
		}
	}

	string Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.LastPropertyName
	{
		get
		{
			return ViewState["LastPropertyName"] as string;
		}
		set
		{
			ViewState["LastPropertyName"] = value;
		}
	}

	Guid Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage.LastPropset
	{
		get
		{
			if (ViewState["LastPropset"] != null)
			{
				return (Guid)ViewState["LastPropset"];
			}
			return Guid.Empty;
		}
		set
		{
			ViewState["LastPropset"] = value;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		helper = new Microsoft.Office.Server.Search.Internal.UI.ListCrawledPropertiesPageHelper(this, base.FormatPageUrl, _PageLevel);
		helper.Onload(base.IsPostBack);
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		helper.OnPreRender(this);
		SetActiveToolbar(Microsoft.Office.Server.Search.Administration.SchemaUtilities.SchemaPageType.CrawledProperties);
		string text = null;
		text = (string.IsNullOrEmpty(((Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage)this).CategoryName) ? SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Schema_CrawledProperties_Label)) : SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ListCrawledPropertiesCategoryNoSearchApp_PageTitle_Text), new object[1] { ((Microsoft.Office.Server.Search.Internal.UI.IListCrawledPropertiesPage)this).CategoryName })));
		pageHeader.Text = text;
		pageTitle.Text = text;
		SearchObjectLevel? pageLevel = _PageLevel;
		if (pageLevel.GetValueOrDefault() == SearchObjectLevel.SPWeb && pageLevel.HasValue)
		{
			editMapPropertyMenuItem.ImageUrl = LayoutsPageBase.MakeImageUrl("blank.gif");
			editMapPropertyMenuItem.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawledPropertyList_Menu_ViewProperty_Text);
			editMapPropertyMenuItem.Title = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawledPropertyList_Menu_ViewProperty_Text);
		}
	}

	public void RaisePostBackEvent(string eventArgument)
	{
		helper.RaisePostBackEvent(eventArgument);
	}
}
