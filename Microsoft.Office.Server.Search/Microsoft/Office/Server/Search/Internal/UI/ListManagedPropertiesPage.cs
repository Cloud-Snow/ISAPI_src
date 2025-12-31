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
public class ListManagedPropertiesPage : SchemaToolbarAdminPageBase, Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage, IPostBackEventHandler
{
	protected ToolBarButton newPropertyButton;

	protected SPGridView ListManagedProperties;

	protected SPGridViewPager Pager;

	protected Label propertyCount;

	protected Label pageLevelErrorLabel;

	protected Label pagePropertyRangeLabel;

	protected TextBox managedPropertyTextBox;

	protected MenuItemTemplate editMapPropertyMenuItem;

	protected MenuItemTemplate deleteMenuItem;

	protected MenuItemTemplate aboutImplicitPropertyMenuItem;

	protected ImageButton btnDefaults;

	protected ImageButton previousButton;

	protected ImageButton nextButton;

	protected TextBox firstPropertyNameHiddenTextBox;

	protected TextBox lastPropertyNameHiddenTextBox;

	protected TextBox previousFirstPropertyNameHiddenTextBox;

	protected TextBox previousLastPropertyNameHiddenTextBox;

	protected TextBox firstPropertyNumberHiddenTextBox;

	protected TextBox lastPropertyNumberHiddenTextBox;

	protected TextBox traverseDirectionForwardHiddenTextBox;

	private Microsoft.Office.Server.Search.Internal.UI.ListManagedPropertiesPageHelper helper;

	Microsoft.Office.Server.Search.Administration.SchemaManager Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.SchemaMgr => SchemaManager;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.ManagedPropertyTextBox => managedPropertyTextBox;

	ToolBarButton Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.NewPropertyButton
	{
		get
		{
			return newPropertyButton;
		}
		set
		{
			newPropertyButton = value;
		}
	}

	TextBox Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.FirstPropertyNameHiddenTextBox => firstPropertyNameHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.LastPropertyNameHiddenTextBox => lastPropertyNameHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.PreviousFirstPropertyNameHiddenTextBox => previousFirstPropertyNameHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.PreviousLastPropertyNameHiddenTextBox => previousLastPropertyNameHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.FirstPropertyNumberHiddenTextBox => firstPropertyNumberHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.LastPropertyNumberHiddenTextBox => lastPropertyNumberHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.TraverseDirectionForwardHiddenTextBox => traverseDirectionForwardHiddenTextBox;

	ImageButton Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.PreviousButton => previousButton;

	ImageButton Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.NextButton => nextButton;

	SPGridView Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.ListManagedProperties
	{
		get
		{
			return ListManagedProperties;
		}
		set
		{
			ListManagedProperties = value;
		}
	}

	ToolBar Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.LinksToolBar => LinksToolBar;

	MenuItemTemplate Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.EditMapPropertyMenuItem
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

	MenuItemTemplate Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.DeleteMenuItem
	{
		get
		{
			return deleteMenuItem;
		}
		set
		{
			deleteMenuItem = value;
		}
	}

	MenuItemTemplate Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.AboutImplicitPropertyMenuItem
	{
		get
		{
			return aboutImplicitPropertyMenuItem;
		}
		set
		{
			aboutImplicitPropertyMenuItem = value;
		}
	}

	ImageButton Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.BtnDefaults => btnDefaults;

	Label Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.PropertyCount
	{
		get
		{
			return propertyCount;
		}
		set
		{
			propertyCount = value;
		}
	}

	Label Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.PagePropertyRangeLabel
	{
		get
		{
			return pagePropertyRangeLabel;
		}
		set
		{
			pagePropertyRangeLabel = value;
		}
	}

	SPGridViewPager Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.Pager => Pager;

	Label Microsoft.Office.Server.Search.Internal.UI.IListManagedPropertiesPage.PageLevelErrorLabel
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
		helper = new Microsoft.Office.Server.Search.Internal.UI.ListManagedPropertiesPageHelper(this, base.FormatPageUrl, _PageLevel);
		previousButton.Click += helper.PreviousButtonClicked;
		nextButton.Click += helper.NextButtonClicked;
		btnDefaults.Click += helper.SearchButtonClicked;
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		helper.OnPreRender(this);
		SetActiveToolbar(Microsoft.Office.Server.Search.Administration.SchemaUtilities.SchemaPageType.ManagedProperties);
		newPropertyButton.NavigateUrl = FormatPageUrl("managedproperty.aspx");
		string text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Schema_ManagedProperties_Label));
		pageHeader.Text = text;
		pageTitle.Text = text;
		SearchObjectLevel? pageLevel = _PageLevel;
		if (pageLevel.GetValueOrDefault() == SearchObjectLevel.SPWeb && pageLevel.HasValue)
		{
			newPropertyButton.Visible = false;
			deleteMenuItem.Visible = false;
			editMapPropertyMenuItem.ImageUrl = LayoutsPageBase.MakeImageUrl("blank.gif");
			editMapPropertyMenuItem.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedPropertyList_Menu_ViewProperty_Text);
			editMapPropertyMenuItem.Title = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedPropertyList_Menu_ViewProperty_Text);
		}
	}

	public void RaisePostBackEvent(string eventArgument)
	{
		helper.RaisePostBackEvent(eventArgument);
	}
}
