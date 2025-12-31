using System;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Internal.UI;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.Search.Admin.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The CategoryList class is no longer supported and will be removed in a future release.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class CategoryList : QueryResultBase
{
	private Schema schemaManager;

	private HtmlMenuLoc menu;

	public CategoryList(Schema schemaManager)
	{
		this.schemaManager = schemaManager;
		base.TitleLocId = LocStringId.CategoryList_Title;
		base.ColumnURIs = "CategoryName; NumberOfProperties";
		base.ColumnDisplayNames = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.CategoryList_CategoryName_Text) + "; " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.CategoryList_NumberOfProperties_Text);
		base.DataColumnURISchema = base.ColumnURIs + "; DAV:href";
		base.MaxMatchingItemsNumber = 100;
		base.SupportPaging = true;
		SupportShowHideDetail = false;
		base.SupportItemIcon = true;
		base.IsItemIconClickable = true;
		base.SupportActionsMenu = true;
	}

	internal override void PreRenderManagementControl()
	{
		ToolBarButton toolBarButton = new ToolBarButton();
		toolBarButton.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Schema_ManagedProperties_Label);
		toolBarButton.ToolTip = toolBarButton.Text;
		toolBarButton.NavigateUrl = SearchApplicationAdminPageBase.FormatPageUrl("/_admin/search/listmanagedproperties.aspx", schemaManager.SearchApplication);
		m_ctrlManagementToolBar.Controls.Add(toolBarButton);
		m_ctrlManagementToolBar.Controls.Add(new ToolBarCenterSpace());
		base.PreRenderManagementControl();
	}

	protected override void OnInit(object sender, EventArgs e)
	{
		base.FixLayout = false;
		base.OnInit(sender, e);
		base.ColumnNumberForEachItem = m_rgColumnURIs.Length;
	}

	protected override void CreateChildControls()
	{
		Table table = new Table();
		Controls.Add(table);
		TableRow tableRow = new TableRow();
		table.Rows.Add(tableRow);
		TableCell tableCell = new TableCell();
		tableRow.Cells.Add(tableCell);
		TextBoxLoc textBoxLoc = new TextBoxLoc();
		textBoxLoc.ID = "queryBox";
		textBoxLoc.Attributes.Add("onkeypress", "QueryBoxKeyDown(event);");
		tableCell.Controls.Add(textBoxLoc);
		tableCell = new TableCell();
		tableRow.Cells.Add(tableCell);
		HyperLinkLoc hyperLinkLoc = new HyperLinkLoc();
		hyperLinkLoc.AllowScriptInUrl = true;
		hyperLinkLoc.Text = string.Empty;
		hyperLinkLoc.ImageUrl = ResourceFilePath.SharedImageUrl("icongo01.gif");
		hyperLinkLoc.NavigateUrl = "javascript:SearchForProperties()";
		tableCell.Controls.Add(hyperLinkLoc);
		string key = "__SearchForProperties__";
		if (!Page.ClientScript.IsClientScriptBlockRegistered(key))
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("<script language=\"javascript\">\r\n                            function QueryBoxKeyDown(event1)\r\n                            {\r\n                                var kCode = String.fromCharCode(event1.keyCode);\r\n                                if(kCode == \"\\n\" || kCode == \"\\r\")\r\n                                {   \r\n                                    SearchForProperties();\r\n                                }\r\n                            }\r\n                            function SearchForProperties()\r\n                            {\r\n                                window.location = '");
			stringBuilder.Append(SearchApplicationAdminPageBase.FormatPageUrl("listcrawledproperties.aspx", schemaManager.SearchApplication));
			stringBuilder.Append("&find=' + document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(textBoxLoc.ClientID) + "').value; return false");
			stringBuilder.Append("}\r\n                            </script>");
			Page.ClientScript.RegisterClientScriptBlock(GetType(), key, stringBuilder.ToString());
		}
		base.CreateChildControls();
	}

	internal override string GetItemIconUrl(object oneDataRow, string strContentclass, string strFileName, int iPixelSize, out string strDescription)
	{
		strDescription = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.CategoryList_ViewPropertiesInThisCategory_Text);
		return ResourceFilePath.SharedImageUrl("folder.gif");
	}

	protected override void CreateActionMenusTemplates()
	{
		CategoryActionHandler categoryActionHandler = new CategoryActionHandler(schemaManager);
		categoryActionHandler.ID = "actionHandler";
		Controls.Add(categoryActionHandler);
		menu = new HtmlMenuLoc();
		Controls.Add(menu);
		menu.ID = "propertyMenu";
		HtmlMenuItemLoc htmlMenuItemLoc = new HtmlMenuItemLoc();
		htmlMenuItemLoc.ID = "editCategoryMenuItem";
		htmlMenuItemLoc.ImageURL = ResourceFilePath.SharedImageUrl("edititem.gif");
		htmlMenuItemLoc.Parameters = "property";
		htmlMenuItemLoc.TextLocId = LocStringId.CategoryList_Menu_EditCategory_Text;
		categoryActionHandler.HookUpMenuItemToAction(htmlMenuItemLoc, "editcategory");
		menu.MenuItems.Add(htmlMenuItemLoc);
		htmlMenuItemLoc = new HtmlMenuItemLoc();
		htmlMenuItemLoc.ID = "deleteMenuItem";
		htmlMenuItemLoc.ImageURL = ResourceFilePath.SharedImageUrl("delete.gif");
		htmlMenuItemLoc.Parameters = "property";
		htmlMenuItemLoc.TextLocId = LocStringId.CategoryList_Menu_Delete_Text;
		categoryActionHandler.HookUpMenuItemToAction(htmlMenuItemLoc, "delete");
		menu.MenuItems.Add(htmlMenuItemLoc);
	}

	protected override string GenerateMenuButtonHtmlForItem(DataRow row, int iRow, string strHtmlInECB)
	{
		string text = (string)row["CategoryName"];
		HtmlMenuButtonLoc htmlMenuButtonLoc = new HtmlMenuButtonLoc();
		htmlMenuButtonLoc.ID = "menu" + iRow.ToString(CultureInfo.InvariantCulture);
		htmlMenuButtonLoc.MenuID = menu.ClientID;
		htmlMenuButtonLoc.DisplayHtml = strHtmlInECB;
		htmlMenuButtonLoc.ClickThruURL = (string)row["DAV:href"];
		htmlMenuButtonLoc.Text = text;
		htmlMenuButtonLoc.Parameters.Add("property", text);
		return htmlMenuButtonLoc.RenderAsHtml();
	}

	protected override object IssueQuery(string strQuery, int startRowIndex, int endRowIndex)
	{
		DataSet dataSet = new DataSet();
		dataSet.Locale = CultureInfo.InvariantCulture;
		DataTable table = new DataTable();
		table.Locale = CultureInfo.InvariantCulture;
		dataSet.Tables.Add(table);
		DataColumn column = new DataColumn("CategoryName");
		table.Columns.Add(column);
		column = new DataColumn("NumberOfProperties");
		table.Columns.Add(column);
		column = new DataColumn("DAV:href");
		table.Columns.Add(column);
		foreach (Category allCategory in schemaManager.AllCategories)
		{
			AddRow(allCategory, ref table);
		}
		return dataSet;
	}

	private void AddRow(Category category, ref DataTable table)
	{
		DataRow dataRow = table.NewRow();
		dataRow["CategoryName"] = category.Name;
		dataRow["NumberOfProperties"] = category.CrawledPropertyCount.ToString(CultureInfo.InvariantCulture);
		dataRow["DAV:href"] = SearchApplicationAdminPageBase.FormatPageUrl("listcrawledproperties.aspx?category=" + SPHttpUtility.UrlKeyValueEncode(category.Name), schemaManager.SearchApplication);
		table.Rows.Add(dataRow);
	}
}
