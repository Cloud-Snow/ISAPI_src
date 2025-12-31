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
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The ScopesList class is no longer supported and will be removed in a future release.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ScopesList : QueryResultBase
{
	private struct GroupBarInfo
	{
		public ScopeDisplayGroup displayGroup;

		public string groupName;

		public int groupCount;
	}

	private ScopesManager scopesManager;

	private SearchServiceApplication searchApplication;

	private HtmlMenuLoc menu;

	private HtmlMenuLoc menuNoDelete;

	private Dictionary<int, List<GroupBarInfo>> groupBars;

	private int rowsRendered;

	private bool bSiteAdmin;

	internal ScopesList(ScopesManager scopesManager, SearchServiceApplication searchApp)
	{
		searchApplication = searchApp;
		this.scopesManager = scopesManager;
		bSiteAdmin = null == searchApp;
		if (!bSiteAdmin)
		{
			base.ColumnURIs = "Title; UpdateStatus; Count";
			base.ColumnDisplayNames = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ViewScopes_TitleColumn_Title) + "; " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ViewScopes_UpdateStatusColumn_Title) + "; " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ViewScopes_ItemsColumn_Title);
		}
		else
		{
			base.ColumnURIs = "Title; UpdateStatus; SharedScope; Count";
			base.ColumnDisplayNames = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ViewScopes_TitleColumn_Title) + "; " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ViewScopes_UpdateStatusColumn_Title) + "; " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ViewScopes_SharedColumn_Title) + "; " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ViewScopes_ItemsColumn_Title);
		}
		base.DataColumnURISchema = base.ColumnURIs + "; ScopeID; DAV:href";
		base.MaxMatchingItemsNumber = 20;
		base.SupportItemIcon = false;
		base.SupportActionsMenu = true;
		base.SupportPaging = true;
		SupportShowHideDetail = false;
		base.FixLayout = false;
		rowsRendered = 0;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected override void OnInit(object sender, EventArgs e)
	{
		base.OnInit(sender, e);
		base.ColumnNumberForEachItem = m_rgColumnURIs.Length;
	}

	internal override void PreRenderManagementControl()
	{
		ToolBarButton toolBarButton = new ToolBarButton();
		toolBarButton.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "newitem.gif");
		toolBarButton.NavigateUrl = (bSiteAdmin ? "scope.aspx" : SearchApplicationAdminPageBase.FormatPageUrl("scope.aspx", searchApplication));
		toolBarButton.TextLocId = LocStringId.ViewScopes_Toolbar_NewScope_Text;
		toolBarButton.ToolTipLocId = LocStringId.ViewScopes_Toolbar_NewScope_ToolTip;
		toolBarButton.AccessKeyLocId = LocStringId.ViewScopes_Toolbar_NewScope_AccessKey;
		toolBarButton.ID = "newScopeButton";
		m_ctrlManagementToolBar.Controls.Add(toolBarButton);
		if (bSiteAdmin)
		{
			m_ctrlManagementToolBar.Controls.Add(new ToolBarSeparator());
			ToolBarButton toolBarButton2 = new ToolBarButton();
			toolBarButton2.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "newitem.gif");
			toolBarButton2.NavigateUrl = "scopedisplaygroup.aspx";
			toolBarButton2.TextLocId = LocStringId.ViewScopes_Toolbar_NewDisplayGroup_Text;
			toolBarButton2.ID = "newDisplayGroupButton";
			m_ctrlManagementToolBar.Controls.Add(toolBarButton2);
		}
		m_ctrlManagementToolBar.Controls.Add(new ToolBarSeparator());
		ToolBarButton toolBarButton3 = new ToolBarButton();
		toolBarButton3.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "refresh.gif");
		toolBarButton3.NavigateUrl = SPUtility.OriginalServerRelativeRequestUrl;
		LocStringId textLocId = (toolBarButton3.ToolTipLocId = LocStringId.ViewScopes_Toolbar_Refresh_Text);
		toolBarButton3.TextLocId = textLocId;
		toolBarButton3.AccessKeyLocId = LocStringId.ViewScopes_Toolbar_Refresh_AccessKey;
		toolBarButton3.ID = "refreshButton";
		m_ctrlManagementToolBar.Controls.Add(toolBarButton3);
		base.PreRenderManagementControl();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected override void CreateActionMenusTemplates()
	{
		ScopeActionHandler scopeActionHandler = new ScopeActionHandler(scopesManager, searchApplication);
		scopeActionHandler.ID = "scopeActionHandler";
		Controls.Add(scopeActionHandler);
		menu = new HtmlMenuLoc();
		Controls.Add(menu);
		menu.ID = "scopeMenu";
		HtmlMenuItemLoc htmlMenuItemLoc = new HtmlMenuItemLoc();
		htmlMenuItemLoc.ID = "editMenuItem";
		htmlMenuItemLoc.ImageURL = ResourceFilePath.SharedImageUrl("edititem.gif");
		htmlMenuItemLoc.Parameters = "scope";
		htmlMenuItemLoc.TextLocId = LocStringId.ViewScopes_TitleECB_Edit_Text;
		scopeActionHandler.HookUpMenuItemToAction(htmlMenuItemLoc, "edit");
		menu.MenuItems.Add(htmlMenuItemLoc);
		htmlMenuItemLoc = new HtmlMenuItemLoc();
		htmlMenuItemLoc.ID = "makeCopyMenuItem";
		htmlMenuItemLoc.Parameters = "scope";
		if (!bSiteAdmin)
		{
			htmlMenuItemLoc.TextLocId = LocStringId.ViewScopes_TitleECB_MakeCopyAsShared_Text;
		}
		else
		{
			htmlMenuItemLoc.TextLocId = LocStringId.ViewScopes_TitleECB_MakeCopy_Text;
		}
		scopeActionHandler.HookUpMenuItemToAction(htmlMenuItemLoc, "makecopy");
		menu.MenuItems.Add(htmlMenuItemLoc);
		htmlMenuItemLoc = new HtmlMenuItemLoc();
		htmlMenuItemLoc.ID = "deleteMenuItem";
		htmlMenuItemLoc.ImageURL = ResourceFilePath.SharedImageUrl("delete.gif");
		htmlMenuItemLoc.Parameters = "scope";
		htmlMenuItemLoc.TextLocId = LocStringId.ViewScopes_TitleECB_Delete_Text;
		scopeActionHandler.HookUpMenuItemToAction(htmlMenuItemLoc, "delete");
		menu.MenuItems.Add(htmlMenuItemLoc);
		menuNoDelete = new HtmlMenuLoc();
		Controls.Add(menuNoDelete);
		menuNoDelete.ID = "scopeMenuNoDelete";
		htmlMenuItemLoc = new HtmlMenuItemLoc();
		htmlMenuItemLoc.ID = "editMenuItem";
		htmlMenuItemLoc.ImageURL = ResourceFilePath.SharedImageUrl("edititem.gif");
		htmlMenuItemLoc.Parameters = "scope";
		htmlMenuItemLoc.TextLocId = LocStringId.ViewScopes_TitleECB_Edit_Text;
		scopeActionHandler.HookUpMenuItemToAction(htmlMenuItemLoc, "edit");
		menuNoDelete.MenuItems.Add(htmlMenuItemLoc);
		htmlMenuItemLoc = new HtmlMenuItemLoc();
		htmlMenuItemLoc.ID = "makeCopyMenuItem";
		htmlMenuItemLoc.Parameters = "scope";
		if (!bSiteAdmin)
		{
			htmlMenuItemLoc.TextLocId = LocStringId.ViewScopes_TitleECB_MakeCopyAsShared_Text;
		}
		else
		{
			htmlMenuItemLoc.TextLocId = LocStringId.ViewScopes_TitleECB_MakeCopy_Text;
		}
		scopeActionHandler.HookUpMenuItemToAction(htmlMenuItemLoc, "makecopy");
		menuNoDelete.MenuItems.Add(htmlMenuItemLoc);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="row"></param>
	/// <param name="iRow"></param>
	/// <param name="strHtmlInECB"></param>
	protected override string GenerateMenuButtonHtmlForItem(DataRow row, int iRow, string strHtmlInECB)
	{
		int num = int.Parse((string)row["ScopeID"], NumberFormatInfo.CurrentInfo);
		Scope scope = scopesManager.AllScopes[num];
		HtmlMenuButtonLoc htmlMenuButtonLoc = new HtmlMenuButtonLoc();
		htmlMenuButtonLoc.ID = "menu" + iRow;
		htmlMenuButtonLoc.MenuID = ((scope.IsShared && bSiteAdmin) ? menuNoDelete.ClientID : menu.ClientID);
		htmlMenuButtonLoc.DisplayHtml = strHtmlInECB;
		htmlMenuButtonLoc.ClickThruURL = (bSiteAdmin ? ("viewscopesettings.aspx?scope=" + num) : (SearchApplicationAdminPageBase.FormatPageUrl("viewscopesettings.aspx", searchApplication) + "&scope=" + num));
		htmlMenuButtonLoc.Text = scope.Name;
		htmlMenuButtonLoc.Parameters.Add("scope", num.ToString(NumberFormatInfo.CurrentInfo));
		return htmlMenuButtonLoc.RenderAsHtml();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="strQuery"></param>
	/// <param name="startRowIndex"></param>
	/// <param name="endRowIndex"></param>
	protected override object IssueQuery(string strQuery, int startRowIndex, int endRowIndex)
	{
		DataSet dataSet = new DataSet();
		dataSet.Locale = CultureInfo.InvariantCulture;
		DataTable table = new DataTable();
		table.Locale = CultureInfo.InvariantCulture;
		dataSet.Tables.Add(table);
		DataColumn column = new DataColumn("Title");
		table.Columns.Add(column);
		column = new DataColumn("UpdateStatus");
		column.DataType = typeof(Literal);
		table.Columns.Add(column);
		if (bSiteAdmin)
		{
			column = new DataColumn("SharedScope");
			column.DataType = typeof(Literal);
			table.Columns.Add(column);
		}
		column = new DataColumn("Count");
		table.Columns.Add(column);
		column = new DataColumn("ScopeID");
		table.Columns.Add(column);
		column = new DataColumn("DAV:href");
		table.Columns.Add(column);
		groupBars = new Dictionary<int, List<GroupBarInfo>>();
		int num = 0;
		if (!bSiteAdmin)
		{
			GroupBarInfo item = new GroupBarInfo
			{
				groupName = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ViewScopes_SharedColumn_Title)
			};
			int num2 = 0;
			foreach (Scope sharedScope in scopesManager.GetSharedScopes())
			{
				if (sharedScope.DisplayInAdminUI)
				{
					AddRow(sharedScope, ref table);
					num2++;
				}
			}
			item.groupCount = num2;
			if (!groupBars.ContainsKey(num))
			{
				groupBars.Add(num, new List<GroupBarInfo>());
			}
			groupBars[num].Add(item);
			num += num2;
			foreach (Microsoft.Office.Server.Search.Administration.Consumer consumer in scopesManager.Consumers)
			{
				if ("shared" == consumer.Name)
				{
					continue;
				}
				try
				{
					item = new GroupBarInfo
					{
						groupName = consumer.Url.ToString()
					};
					num2 = 0;
					foreach (Scope item2 in scopesManager.GetScopesForSite(consumer.Url))
					{
						if (item2.DisplayInAdminUI)
						{
							AddRow(item2, ref table);
							num2++;
						}
					}
					item.groupCount = num2;
					if (!groupBars.ContainsKey(num))
					{
						groupBars.Add(num, new List<GroupBarInfo>());
					}
					groupBars[num].Add(item);
					num += num2;
				}
				catch (DeletedConcurrencyException)
				{
				}
			}
		}
		else
		{
			Uri siteUrl = new Uri(SPContext.Current.Site.Url);
			GroupBarInfo item;
			int num2;
			foreach (ScopeDisplayGroup item3 in scopesManager.GetDisplayGroupsForSite(siteUrl))
			{
				if (!item3.DisplayInAdminUI)
				{
					continue;
				}
				item = new GroupBarInfo
				{
					displayGroup = item3,
					groupName = item3.Name
				};
				num2 = 0;
				foreach (Scope item4 in item3)
				{
					if (item4.DisplayInAdminUI)
					{
						AddRow(item4, ref table);
						num2++;
					}
				}
				item.groupCount = num2;
				if (!groupBars.ContainsKey(num))
				{
					groupBars.Add(num, new List<GroupBarInfo>());
				}
				groupBars[num].Add(item);
				num += num2;
			}
			item = new GroupBarInfo
			{
				displayGroup = null,
				groupName = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ViewScopes_ScopesByDG_UnusedScopes)
			};
			num2 = 0;
			foreach (Scope item5 in scopesManager.GetUnusedScopesForSite(siteUrl))
			{
				if (item5.DisplayInAdminUI)
				{
					AddRow(item5, ref table);
					num2++;
				}
			}
			item.groupCount = num2;
			if (!groupBars.ContainsKey(num))
			{
				groupBars.Add(num, new List<GroupBarInfo>());
			}
			groupBars[num].Add(item);
		}
		return dataSet;
	}

	private void AddRow(Scope scope, ref DataTable table)
	{
		bool fUpgradedSite = false;
		bool flag;
		using (SPSite sPSite = scope.OwningSite)
		{
			if (sPSite == null)
			{
				fUpgradedSite = true;
				flag = true;
			}
			else
			{
				SiteSettings siteSettings = new SiteSettings(SPContext.Current.Site);
				if (siteSettings.GetUpgradeStatus() == SiteSettingsUpgradeStatus.UpgradeComplete)
				{
					fUpgradedSite = true;
				}
				flag = false;
			}
		}
		bool bPlainText = (flag && bSiteAdmin) || (!flag && !bSiteAdmin);
		DataRow dataRow = table.NewRow();
		dataRow["Title"] = scope.Name;
		Literal literal = new Literal();
		literal.Text = Microsoft.Office.Server.Search.Administration.ScopesUtilities.FriendlyScopeCompilationState(scope, scopesManager, bPlainText, fUpgradedSite, searchApplication);
		dataRow["UpdateStatus"] = literal;
		if (bSiteAdmin)
		{
			Literal literal2 = new Literal();
			literal2.Text = (flag ? "<img src=\"/_layouts/images/chkmrk.gif\"/>" : string.Empty);
			dataRow["SharedScope"] = literal2;
		}
		ScopeCompilationState compilationState = scope.CompilationState;
		string value;
		if (compilationState == ScopeCompilationState.Empty || ScopeCompilationState.Invalid == compilationState)
		{
			value = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ViewScopes_ItemsColumn_Empty_Text);
		}
		else
		{
			try
			{
				value = scope.Count.ToString(NumberFormatInfo.CurrentInfo);
			}
			catch (Exception)
			{
				value = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ViewScopes_ItemsColumn_NotAvailable_Text);
			}
		}
		dataRow["Count"] = value;
		dataRow["ScopeID"] = scope.ID.ToString(NumberFormatInfo.CurrentInfo);
		dataRow["DAV:href"] = (bSiteAdmin ? ("viewscopesettings.aspx?scope=" + scope.ID) : (SearchApplicationAdminPageBase.FormatPageUrl("viewscopesettings.aspx", searchApplication) + "&scope=" + scope.ID));
		table.Rows.Add(dataRow);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="dataRow"></param>
	/// <param name="sbRenderRowHtml"></param>
	/// <param name="rowID"></param>
	/// <param name="strStyleClass"></param>
	/// <param name="iIndexOfItemInDataSet"></param>
	/// <param name="iIndexOfItemInGroup"></param>
	protected override void GenerateHtmlOneRowForOneItem(DataRow dataRow, StringBuilder sbRenderRowHtml, int rowID, string strStyleClass, int iIndexOfItemInDataSet, int iIndexOfItemInGroup)
	{
		if (rowID == 0 && rowsRendered == 0)
		{
			if (groupBars.ContainsKey(iIndexOfItemInDataSet))
			{
				foreach (GroupBarInfo item in groupBars[iIndexOfItemInDataSet])
				{
					if (!bSiteAdmin)
					{
						GenerateHtmlForConsumerBar(sbRenderRowHtml, item);
					}
					else
					{
						GenerateHtmlForDisplayGroupBar(sbRenderRowHtml, item);
					}
				}
			}
			else if (iIndexOfItemInGroup == 0)
			{
				int num = 0;
				foreach (int key in groupBars.Keys)
				{
					if (key > num && key < iIndexOfItemInDataSet)
					{
						num = key;
					}
				}
				GroupBarInfo info = groupBars[num][groupBars[num].Count - 1];
				if (!bSiteAdmin)
				{
					GenerateHtmlForConsumerBar(sbRenderRowHtml, info);
				}
				else
				{
					GenerateHtmlForDisplayGroupBar(sbRenderRowHtml, info);
				}
			}
		}
		base.GenerateHtmlOneRowForOneItem(dataRow, sbRenderRowHtml, rowID, strStyleClass, iIndexOfItemInDataSet, iIndexOfItemInGroup);
		if (rowID == 0 && groupBars.ContainsKey(iIndexOfItemInDataSet + 1))
		{
			foreach (GroupBarInfo item2 in groupBars[iIndexOfItemInDataSet + 1])
			{
				if (!bSiteAdmin)
				{
					GenerateHtmlForConsumerBar(sbRenderRowHtml, item2);
				}
				else
				{
					GenerateHtmlForDisplayGroupBar(sbRenderRowHtml, item2);
				}
			}
		}
		rowsRendered++;
	}

	private void GenerateHtmlForConsumerBar(StringBuilder sb, GroupBarInfo info)
	{
		EndRow(sb);
		BeginRow(sb);
		sb.Append("<td class=\"srch-groupbar ms-vb2 ms-srchAlignTop\" colspan=5>");
		sb.Append(SPHttpUtility.HtmlEncode(info.groupName));
		sb.Append("&nbsp;(");
		sb.Append(info.groupCount);
		sb.Append(")</td>");
		EndRow(sb);
		BeginRow(sb);
	}

	private void GenerateHtmlForDisplayGroupBar(StringBuilder sb, GroupBarInfo info)
	{
		EndRow(sb);
		BeginRow(sb);
		sb.Append("<td class=\"srch-groupbar ms-vb2 ms-srchAlignTop\" colspan=5>");
		if (info.displayGroup != null)
		{
			sb.Append(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ViewScopes_ScopesByDG_DisplayGroup_Label));
			sb.Append("&nbsp;<a id=\"displayGroupHyperlink");
			sb.Append(Microsoft.Office.Server.Search.Administration.ScopesUtilities.GetDisplayGroupHtmlIDSuffix(rowsRendered, info.displayGroup));
			sb.Append("\" href=\"");
			string text = "scopedisplaygroup.aspx?group=" + info.displayGroup.ID;
			if (!bSiteAdmin)
			{
				sb.Append(SearchApplicationAdminPageBase.FormatPageUrl(text, searchApplication));
			}
			else
			{
				sb.Append(text);
			}
			sb.Append("\">");
			sb.Append(SPHttpUtility.HtmlEncode(info.groupName));
			sb.Append("</a>");
		}
		else
		{
			sb.Append(SPHttpUtility.HtmlEncode(info.groupName));
		}
		sb.Append("&nbsp;(");
		sb.Append(info.groupCount);
		sb.Append(")</td>");
		EndRow(sb);
		BeginRow(sb);
	}

	private static void BeginRow(StringBuilder sb)
	{
		sb.Append("<tr valign=bottom>");
	}

	private void EndRow(StringBuilder sb)
	{
		sb.Append("</tr>\n");
		if (!GetSpacing(Microsoft.SharePoint.Portal.WebControls.SpacingStyle.VBelowOneItem).Equals("0px", StringComparison.OrdinalIgnoreCase))
		{
			sb.Append("<tr height=\"");
			sb.Append(GetSpacing(Microsoft.SharePoint.Portal.WebControls.SpacingStyle.VBelowOneItem));
			sb.Append("\"><td></td></tr>");
		}
	}
}
