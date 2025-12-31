using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Internal.UI;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.Search.Admin.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The CrawledPropertyList class is no longer supported and will be removed in a future release.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class CrawledPropertyList : QueryResultBase
{
	private enum Mode
	{
		Category,
		Find,
		FindInCategory
	}

	private Mode mode;

	private Category category;

	private string findText;

	private Schema schemaManager;

	private HtmlMenuLoc menu;

	private int count;

	public CrawledPropertyList(Schema schemaManager, Category category, string findText)
	{
		this.schemaManager = schemaManager;
		this.category = category;
		this.findText = findText;
		if (this.findText == null)
		{
			if (this.category == null)
			{
				throw new ArgumentNullException("category");
			}
			mode = Mode.Category;
		}
		else if (category == null)
		{
			mode = Mode.Find;
		}
		else
		{
			mode = Mode.FindInCategory;
		}
		if (Mode.Find == mode)
		{
			Title = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.CrawledPropertyList_TitleBase) + Microsoft.Office.Server.Search.Administration.SchemaUtilities.FormatString(LocStringId.CrawledPropertyList_NamesLike_FormatText, this.findText);
		}
		else
		{
			Title = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.CrawledPropertyList_TitleBase) + this.category.Name;
		}
		base.ColumnURIs = "PropertyName; MappedTo; MappedToContent";
		base.ColumnDisplayNames = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.CrawledPropertyList_PropertyName_Text) + "; " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.CrawledPropertyList_MappedTo_Text) + "; " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.CrawledPropertyList_MappedToContent_Text);
		base.DataColumnURISchema = base.ColumnURIs + "; PropertyCode; DAV:href";
		base.MaxMatchingItemsNumber = 100;
		base.SupportItemIcon = false;
		base.SupportActionsMenu = true;
		base.SupportPaging = true;
		SupportShowHideDetail = false;
		m_bSupportTrimMatchingItemsToStart = true;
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
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<script language=\"javascript\">\r\n                        function QueryBoxKeyDown(event1)\r\n                        {\r\n                            var kCode = String.fromCharCode(event1.keyCode);\r\n                            if(kCode == \"\\n\" || kCode == \"\\r\")\r\n                            {   \r\n                                SearchForProperties();\r\n                            }\r\n                        }\r\n                        function SearchForProperties()\r\n                        {");
		if (Mode.FindInCategory == mode || mode == Mode.Category)
		{
			string value = SearchApplicationAdminPageBase.FormatPageUrl("listcrawledproperties.aspx?category=" + SPHttpUtility.EcmaScriptStringLiteralEncode(category.Name), schemaManager.SearchApplication);
			stringBuilder.Append("window.location = '");
			stringBuilder.Append(value);
			stringBuilder.Append("&find=' + document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(textBoxLoc.ClientID) + "').value;");
		}
		else
		{
			string value2 = SearchApplicationAdminPageBase.FormatPageUrl("ListCategories.aspx", schemaManager.SearchApplication);
			stringBuilder.Append("window.location = '");
			stringBuilder.Append(value2);
			stringBuilder.Append("&find=' + document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(textBoxLoc.ClientID) + "').value;");
		}
		stringBuilder.Append("}\r\n                        </script>");
		Page.ClientScript.RegisterClientScriptBlock(GetType(), key, stringBuilder.ToString());
		base.CreateChildControls();
	}

	internal override void PreRenderManagementControl()
	{
		ToolBarButton toolBarButton = new ToolBarButton();
		toolBarButton.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "upfolder.gif");
		toolBarButton.NavigateUrl = SearchApplicationAdminPageBase.FormatPageUrl("ListCategories.aspx", schemaManager.SearchApplication);
		toolBarButton.TextLocId = LocStringId.CrawledPropertyList_AllCategories_Text;
		m_ctrlManagementToolBar.Controls.Add(toolBarButton);
		m_ctrlManagementToolBar.Controls.Add(new ToolBarSeparator());
		ToolBarButton toolBarButton2 = new ToolBarButton();
		toolBarButton2.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Schema_ManagedProperties_Label);
		toolBarButton2.ToolTip = toolBarButton2.Text;
		toolBarButton2.NavigateUrl = SearchApplicationAdminPageBase.FormatPageUrl("/_admin/search/listmanagedproperties.aspx", schemaManager.SearchApplication);
		m_ctrlManagementToolBar.Controls.Add(toolBarButton2);
		m_ctrlManagementToolBar.Controls.Add(new ToolBarSeparator());
		ToolBarButton toolBarButton3 = new ToolBarButton();
		toolBarButton3.NavigateUrl = SearchApplicationAdminPageBase.FormatPageUrl("/_admin/search/category.aspx?category=" + category.Name, schemaManager.SearchApplication);
		toolBarButton3.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Schema_EditCategory_Label);
		toolBarButton3.ToolTip = toolBarButton3.Text;
		m_ctrlManagementToolBar.Controls.Add(toolBarButton3);
		m_ctrlManagementToolBar.Controls.Add(new ToolBarCenterSpace());
		ToolBarLabel toolBarLabel = new ToolBarLabel();
		toolBarLabel.Text = Microsoft.Office.Server.Search.Administration.SchemaUtilities.FormatString(LocStringId.CrawledPropertyList_Count_FormatText, count);
		m_ctrlManagementToolBar.Controls.Add(toolBarLabel);
		base.PreRenderManagementControl();
	}

	protected override void CreateActionMenusTemplates()
	{
		CrawledPropertyActionHandler crawledPropertyActionHandler = new CrawledPropertyActionHandler(schemaManager);
		crawledPropertyActionHandler.ID = "actionHandler";
		Controls.Add(crawledPropertyActionHandler);
		menu = new HtmlMenuLoc();
		Controls.Add(menu);
		menu.ID = "propertyMenu";
		HtmlMenuItemLoc htmlMenuItemLoc = new HtmlMenuItemLoc();
		htmlMenuItemLoc.ID = "editMapPropertyMenuItem";
		htmlMenuItemLoc.ImageURL = ResourceFilePath.SharedImageUrl("edititem.gif");
		htmlMenuItemLoc.Parameters = "property";
		htmlMenuItemLoc.TextLocId = LocStringId.CrawledPropertyList_Menu_EditMapProperty_Text;
		crawledPropertyActionHandler.HookUpMenuItemToAction(htmlMenuItemLoc, "editmap");
		menu.MenuItems.Add(htmlMenuItemLoc);
	}

	protected override string GenerateMenuButtonHtmlForItem(DataRow row, int iRow, string strHtmlInECB)
	{
		string value = (string)row["PropertyCode"];
		HtmlMenuButtonLoc htmlMenuButtonLoc = new HtmlMenuButtonLoc();
		htmlMenuButtonLoc.ID = "menu" + iRow.ToString(CultureInfo.InvariantCulture);
		htmlMenuButtonLoc.MenuID = menu.ClientID;
		htmlMenuButtonLoc.DisplayHtml = strHtmlInECB;
		htmlMenuButtonLoc.ClickThruURL = (string)row["DAV:href"];
		htmlMenuButtonLoc.Text = (string)row["PropertyName"];
		htmlMenuButtonLoc.Parameters.Add("property", value);
		return htmlMenuButtonLoc.RenderAsHtml();
	}

	protected override object IssueQuery(string strQuery, int startRowIndex, int endRowIndex)
	{
		DataSet dataSet = new DataSet();
		dataSet.Locale = CultureInfo.InvariantCulture;
		DataTable table = new DataTable();
		table.Locale = CultureInfo.InvariantCulture;
		dataSet.Tables.Add(table);
		DataColumn column = new DataColumn("PropertyName");
		table.Columns.Add(column);
		column = new DataColumn("MappedTo");
		column.DataType = typeof(Literal);
		table.Columns.Add(column);
		column = new DataColumn("MappedToContent");
		table.Columns.Add(column);
		column = new DataColumn("PropertyCode");
		table.Columns.Add(column);
		column = new DataColumn("DAV:href");
		table.Columns.Add(column);
		count = 0;
		foreach (CrawledProperty item in mode switch
		{
			Mode.Category => category.GetAllCrawledProperties(), 
			Mode.Find => schemaManager.QueryCrawledProperties(findText, 0, default(Guid), null, forwardDirection: true), 
			Mode.FindInCategory => category.QueryCrawledProperties(findText, 0, default(Guid), null, forwardDirection: true), 
			_ => new List<CrawledProperty>(), 
		})
		{
			if (count >= startRowIndex && count < endRowIndex)
			{
				AddRow(item, ref table);
			}
			count++;
		}
		return dataSet;
	}

	private void AddRow(CrawledProperty property, ref DataTable table)
	{
		DataRow dataRow = table.NewRow();
		dataRow["PropertyName"] = Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(property);
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = true;
		foreach (ManagedProperty mappedManagedProperty in property.GetMappedManagedProperties())
		{
			if (flag)
			{
				flag = false;
			}
			else
			{
				stringBuilder.Append(", ");
			}
			stringBuilder.Append("<a href=\"");
			string value = SearchApplicationAdminPageBase.FormatPageUrl("managedproperty.aspx", schemaManager.SearchApplication);
			stringBuilder.Append(value);
			stringBuilder.Append("&property=");
			stringBuilder.Append(HttpEncodingUtility.HtmlAttributeEncode(mappedManagedProperty.Name));
			stringBuilder.Append("\">");
			stringBuilder.Append(SPHttpUtility.HtmlEncode(mappedManagedProperty.Name));
			stringBuilder.Append("</a>");
		}
		Literal literal = new Literal();
		literal.Text = stringBuilder.ToString();
		dataRow["MappedTo"] = literal;
		dataRow["MappedToContent"] = Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(property.IsMappedToContents);
		string text = (string)(dataRow["PropertyCode"] = Microsoft.Office.Server.Search.Administration.SchemaUtilities.CreateCrawledPropertyParameters(property));
		dataRow["DAV:href"] = SearchApplicationAdminPageBase.FormatPageUrl("crawledproperty.aspx?" + text, schemaManager.SearchApplication);
		table.Rows.Add(dataRow);
	}
}
