using System;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Internal.UI;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.Search.Admin.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The ManagedPropertyList class is no longer supported and will be removed in a future release.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ManagedPropertyList : QueryResultBase
{
	private Schema schemaManager;

	private HtmlMenuLoc menu;

	private PageLevelError pageLevelError;

	public ManagedPropertyList(Schema schemaManager, PageLevelError pageLevelError)
	{
		this.schemaManager = schemaManager;
		this.pageLevelError = pageLevelError;
		base.TitleLocId = LocStringId.ManagedPropertyList_Title;
		base.ColumnURIs = "PropertyName; Type; UserDefined; AllowScoping; Optimized; Mappings";
		base.ColumnDisplayNames = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManagedPropertyList_PropertyName_Text) + "; " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManagedPropertyList_Type_Text) + "; " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManagedPropertyList_UserDefined_Text) + "; " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManagedPropertyList_AllowScoping_Text) + "; " + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManagedPropertyList_Optimized_Text) + "; " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManagedPropertyList_Mappings_Text);
		base.DataColumnURISchema = base.ColumnURIs + "; DAV:href";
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

	internal override void PreRenderManagementControl()
	{
		ToolBarButton toolBarButton = new ToolBarButton();
		toolBarButton.ID = "newPropertyButton";
		toolBarButton.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "newitem.gif");
		toolBarButton.NavigateUrl = SearchApplicationAdminPageBase.FormatPageUrl("managedproperty.aspx", schemaManager.SearchApplication);
		toolBarButton.TextLocId = LocStringId.ManagedPropertyList_NewManagedProperty_Text;
		toolBarButton.ToolTipLocId = LocStringId.ManagedPropertyList_NewManagedProperty_Tip_Text;
		m_ctrlManagementToolBar.Controls.Add(toolBarButton);
		m_ctrlManagementToolBar.Controls.Add(new ToolBarSeparator());
		ToolBarButton toolBarButton2 = new ToolBarButton();
		toolBarButton2.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Schema_CrawledProperties_Label);
		toolBarButton2.ToolTip = toolBarButton2.Text;
		toolBarButton2.NavigateUrl = SearchApplicationAdminPageBase.FormatPageUrl("/_admin/search/listcrawledproperties.aspx", schemaManager.SearchApplication);
		m_ctrlManagementToolBar.Controls.Add(toolBarButton2);
		m_ctrlManagementToolBar.Controls.Add(new ToolBarCenterSpace());
		ToolBarLabel toolBarLabel = new ToolBarLabel();
		toolBarLabel.Text = Microsoft.Office.Server.Search.Administration.SchemaUtilities.FormatString(LocStringId.ManagedPropertyList_Count_FormatText, schemaManager.AllManagedProperties.Count);
		m_ctrlManagementToolBar.Controls.Add(toolBarLabel);
		base.PreRenderManagementControl();
	}

	protected override void CreateActionMenusTemplates()
	{
		ManagedPropertyActionHandler managedPropertyActionHandler = new ManagedPropertyActionHandler(pageLevelError, schemaManager);
		managedPropertyActionHandler.ID = "actionHandler";
		Controls.Add(managedPropertyActionHandler);
		menu = new HtmlMenuLoc();
		Controls.Add(menu);
		menu.ID = "propertyMenu";
		HtmlMenuItemLoc htmlMenuItemLoc = new HtmlMenuItemLoc();
		htmlMenuItemLoc.ID = "editMapPropertyMenuItem";
		htmlMenuItemLoc.ImageURL = ResourceFilePath.SharedImageUrl("edititem.gif");
		htmlMenuItemLoc.Parameters = "property";
		htmlMenuItemLoc.TextLocId = LocStringId.ManagedPropertyList_Menu_EditMapProperty_Text;
		managedPropertyActionHandler.HookUpMenuItemToAction(htmlMenuItemLoc, "editmap");
		menu.MenuItems.Add(htmlMenuItemLoc);
		htmlMenuItemLoc = new HtmlMenuItemLoc();
		htmlMenuItemLoc.ID = "deleteMenuItem";
		htmlMenuItemLoc.ImageURL = ResourceFilePath.SharedImageUrl("delete.gif");
		htmlMenuItemLoc.Parameters = "property";
		htmlMenuItemLoc.TextLocId = LocStringId.ManagedPropertyList_Menu_Delete_Text;
		managedPropertyActionHandler.HookUpMenuItemToAction(htmlMenuItemLoc, "delete");
		menu.MenuItems.Add(htmlMenuItemLoc);
	}

	protected override string GenerateMenuButtonHtmlForItem(DataRow row, int iRow, string strHtmlInECB)
	{
		string text = (string)row["PropertyName"];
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
		DataColumn column = new DataColumn("PropertyName");
		table.Columns.Add(column);
		column = new DataColumn("Type");
		table.Columns.Add(column);
		column = new DataColumn("UserDefined");
		table.Columns.Add(column);
		column = new DataColumn("AllowScoping");
		table.Columns.Add(column);
		column = new DataColumn("Optimized");
		table.Columns.Add(column);
		column = new DataColumn("Mappings");
		column.DataType = typeof(Literal);
		table.Columns.Add(column);
		column = new DataColumn("DAV:href");
		table.Columns.Add(column);
		int num = 0;
		foreach (ManagedProperty allManagedProperty in schemaManager.AllManagedProperties)
		{
			if (num < endRowIndex)
			{
				if (num >= startRowIndex)
				{
					AddRow(allManagedProperty, ref table);
				}
				num++;
				continue;
			}
			break;
		}
		return dataSet;
	}

	private void AddRow(ManagedProperty property, ref DataTable table)
	{
		DataRow dataRow = table.NewRow();
		dataRow["PropertyName"] = property.Name;
		dataRow["Type"] = Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(property.ManagedType);
		dataRow["UserDefined"] = Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(!property.DeleteDisallowed);
		dataRow["AllowScoping"] = Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(property.EnabledForScoping);
		bool yesNo = (property.ManagedType == ManagedDataType.Text && !property.RetrievableForResultsOnly && property.MaxCharactersInPropertyStoreIndex > 0) || (!property.IsInFixedColumnOptimizedResults && property.QueryPropertyBlob && property.PutInPropertyBlob);
		dataRow["Optimized"] = Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(yesNo);
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = true;
		int num = 0;
		foreach (CrawledProperty mappedCrawledProperty in property.GetMappedCrawledProperties(4))
		{
			if (flag)
			{
				flag = false;
			}
			else
			{
				stringBuilder.Append(", ");
			}
			if (num >= 3)
			{
				stringBuilder.Append("...");
				break;
			}
			stringBuilder.Append("<a href=\"");
			string value = SearchApplicationAdminPageBase.FormatPageUrl("crawledproperty.aspx", schemaManager.SearchApplication);
			stringBuilder.Append(value);
			stringBuilder.Append("&" + HttpEncodingUtility.HtmlAttributeEncode(Microsoft.Office.Server.Search.Administration.SchemaUtilities.CreateCrawledPropertyParameters(mappedCrawledProperty)));
			stringBuilder.Append("\">");
			stringBuilder.Append(SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(mappedCrawledProperty)));
			stringBuilder.Append("</a>");
			num++;
		}
		Literal literal = new Literal();
		literal.Text = stringBuilder.ToString();
		dataRow["Mappings"] = literal;
		dataRow["DAV:href"] = SearchApplicationAdminPageBase.FormatPageUrl("managedproperty.aspx?property=" + SPHttpUtility.UrlKeyValueEncode(property.Name), schemaManager.SearchApplication);
		table.Rows.Add(dataRow);
	}
}
