using System;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Xml.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.SocialData;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:sharepoint:portal:quicklinks")]
public class QuickLinksMacroView : PrivacyItemView
{
	private const string strCheckboxName = "qcbCheckedUsers";

	private const string strToggleboxName = "qcbToggleUsers";

	protected int m_sortCol;

	private SortDirection m_sortDirection;

	private string m_strMenuID = "mnuQuickLinks";

	private string m_strDeleteID = "itmDelete";

	private string m_strEditID = "itmEdit";

	private string m_strHiddenActionToPerformName;

	private string m_strHiddenParamOneName;

	private string m_strHiddenActionToPerformRef;

	private string m_strHiddenParamOneRef;

	private string m_strHiddenSortCol = "SortColumn";

	private string m_strHiddenSortDir = "SortDirection";

	private string m_strDeleteOperation = "DeleteQuickLink";

	private string m_strDeleteMultOperation = "DeleteMultQuickLink";

	private string m_strEditMultOperation = "EditMultQuickLink";

	private string m_strCopyToTagMultOperation = "CopyToTagMultQuickLink";

	private HtmlMenu m_MenuQuickLinks;

	private bool m_bShowNewButton = true;

	private bool m_bShowEditButton = true;

	private bool m_bShowSuggestButton;

	private bool m_bShowDeleteButton = true;

	private bool m_bShowCopyToTagButton = true;

	private bool m_bShowItemIcon = true;

	private bool m_bShowItemMenu = true;

	public bool ShowNewButton
	{
		get
		{
			return m_bShowNewButton;
		}
		set
		{
			m_bShowNewButton = value;
		}
	}

	public bool ShowEditButton
	{
		get
		{
			return m_bShowEditButton;
		}
		set
		{
			m_bShowEditButton = value;
		}
	}

	public bool ShowSuggestButton
	{
		get
		{
			return m_bShowSuggestButton;
		}
		set
		{
			m_bShowSuggestButton = value;
		}
	}

	public bool ShowDeleteButton
	{
		get
		{
			return m_bShowDeleteButton;
		}
		set
		{
			m_bShowDeleteButton = value;
		}
	}

	public bool ShowCopyToTagButton
	{
		get
		{
			if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DeprecateTagsAndNotesUI))
			{
				return false;
			}
			return m_bShowCopyToTagButton;
		}
		set
		{
			m_bShowCopyToTagButton = value;
		}
	}

	public bool ShowItemIcon
	{
		get
		{
			return m_bShowItemIcon;
		}
		set
		{
			m_bShowItemIcon = value;
		}
	}

	public bool ShowItemMenu
	{
		get
		{
			return m_bShowItemMenu;
		}
		set
		{
			m_bShowItemMenu = value;
		}
	}

	public QuickLinksMacroView()
		: this(new QuickLinkProvider())
	{
	}

	public QuickLinksMacroView(LinkProvider linkProvider)
		: base(linkProvider)
	{
		base.ResultListID = "SPS_QLMAC";
		base.ColumnWidths = "50%;";
		base.ColumnWidths += "30%;";
		base.ColumnWidths += "20%;";
		base.ColumnDisplayNames = StringResourceManager.GetString(LocStringId.QuickLinks_Title_Text) + "; ";
		base.ColumnDisplayNames = base.ColumnDisplayNames + StringResourceManager.GetString(LocStringId.QuickLinks_Group_Text) + "; ";
		base.ColumnDisplayNames = base.ColumnDisplayNames + StringResourceManager.GetString(LocStringId.QuickLinks_IsPublicColumn_Text) + "; ";
		base.ColumnURIs = "Title; ";
		base.ColumnURIs += "Group; ";
		base.ColumnURIs += "Privacy; ";
		base.ColumnNumberForEachItem = 3;
		base.GroupByList = StringResourceManager.GetString(LocStringId.QuickLinks_Group_Text) + ", ";
		base.GroupByList += "Group; ";
		SupportRowSeparator = true;
		base.UseAlternatingColors = true;
		base.MaxMatchingItemsNumber = -1;
		base.FixLayout = false;
	}

	protected override void OnInit(object sender, EventArgs e)
	{
		HandleSorts();
		base.IncludeManagementControls = true;
		base.SupportActionsMenu = true;
		base.SupportPaging = false;
		base.SupportGroupBy = true;
		base.MaxGroupPreviewNum = -1;
		base.MaxMatchingItemsNumber = 0;
		base.SpacingStyleSheetID = 42;
		IconColumnWidth = "47px";
		m_strHiddenActionToPerformName = "operation";
		m_strHiddenParamOneName = "linkID";
		m_strHiddenActionToPerformRef = "document.forms[0].elements['" + m_strHiddenActionToPerformName + "']";
		m_strHiddenParamOneRef = "document.forms[0].elements['" + m_strHiddenParamOneName + "']";
		RegisterScript();
		base.TextForNoResults = "  ";
		base.OnInit(sender, e);
	}

	private void HandleSorts()
	{
		HttpRequest request = HttpContext.Current.Request;
		if (!string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(request, m_strHiddenSortCol, SPRequestParameterSource.Form)))
		{
			m_sortCol = SPRequestParameterUtility.GetValue<int?>(request, m_strHiddenSortCol, NumberFormatInfo.CurrentInfo, SPRequestParameterSource.Form, 0).Value;
		}
		int? value = SPRequestParameterUtility.GetValue<int?>(request, m_strHiddenSortDir, NumberFormatInfo.CurrentInfo, SPRequestParameterSource.Form, 0);
		if (value.HasValue)
		{
			if (value.Value == 0)
			{
				m_sortDirection = SortDirection.Ascending;
			}
			else
			{
				m_sortDirection = SortDirection.Descending;
			}
		}
	}

	protected override DataSet GetDataSet()
	{
		StopProcessingRequestIfNotNeeded();
		DataSet dataSet = m_LinkProvider.GetDataSet(Page);
		if (dataSet != null)
		{
			dataSet.Tables[0].Columns["PageURL"].ColumnName = "DAV:href";
			string text = m_rgColumnURIs[m_sortCol];
			text = ((m_sortDirection != SortDirection.Ascending) ? (text + " DESC") : (text + " ASC"));
			DataView defaultView = dataSet.Tables[0].DefaultView;
			defaultView.Sort = text;
			dataSet.Tables.Clear();
			dataSet.Tables.Add(defaultView.ToTable());
		}
		return dataSet;
	}

	protected override void OnLoad(object sender, EventArgs e)
	{
		if (Page.IsPostBack)
		{
			m_LinkProvider.OnInit(GetUserProfile());
			PerformAction();
		}
		base.OnLoad(sender, e);
	}

	private void DeleteOneLink(string strLinkId)
	{
		try
		{
			m_LinkProvider.Delete(int.Parse(strLinkId, NumberFormatInfo.CurrentInfo));
		}
		catch (PrivacyItemNotFoundException)
		{
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(929593963u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "QuickLinks multiple delete exception: User = {0}, LinkId = {1}, Exception = {2}.", (string)((IPersonalPage)Page).MyProfile["AccountName"].Value, strLinkId, ex2);
		}
	}

	private void CopyOneLinkToTag(string strLinkId)
	{
		try
		{
			if (m_LinkProvider is QuickLinkProvider quickLinkProvider)
			{
				quickLinkProvider.CopyToTag(int.Parse(strLinkId, NumberFormatInfo.CurrentInfo));
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1681157745u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "QuickLinks multiple tag creation exception: User = {0}, LinkId = {1}, Exception = {2}.", (string)((IPersonalPage)Page).MyProfile["AccountName"].Value, strLinkId, ex);
		}
	}

	private void PerformAction()
	{
		if (!ShowDeleteButton && !ShowEditButton && !ShowCopyToTagButton)
		{
			return;
		}
		string value = SPRequestParameterUtility.GetValue<string>(Page.Request, m_strHiddenActionToPerformName, SPRequestParameterSource.Form);
		string value2 = SPRequestParameterUtility.GetValue<string>(Page.Request, m_strHiddenParamOneName, SPRequestParameterSource.Form);
		string value3 = SPRequestParameterUtility.GetValue<string>(Page.Request, "qcbCheckedUsers", SPRequestParameterSource.Form);
		checked
		{
			if (value == m_strDeleteOperation)
			{
				DeleteOneLink(value2);
				m_LinkProvider.Refresh();
			}
			else if (value == m_strDeleteMultOperation)
			{
				if (value3 == null || value3.Length <= 0)
				{
					return;
				}
				bool flag = true;
				int num = 0;
				while (flag)
				{
					int num2 = value3.IndexOf(",", num);
					if (num2 == -1)
					{
						num2 = value3.Length;
						flag = false;
					}
					string strLinkId = value3.Substring(num, num2 - num);
					num = num2 + 1;
					DeleteOneLink(strLinkId);
				}
				if (num > 0)
				{
					m_LinkProvider.Refresh();
				}
			}
			else if (value == m_strEditMultOperation)
			{
				string mySitePortalLayoutsUrl = UserProfileGlobal.GetMySitePortalLayoutsUrl(GetUserProfile(), "QuickLinks.aspx");
				mySitePortalLayoutsUrl = mySitePortalLayoutsUrl + "?Mode=" + m_LinkProvider.LinkMode;
				mySitePortalLayoutsUrl = mySitePortalLayoutsUrl + "&LinkID=" + value3;
				SPUtility.Redirect(mySitePortalLayoutsUrl, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
			}
			else
			{
				if (!(value == m_strCopyToTagMultOperation))
				{
					return;
				}
				if (value3 != null && value3.Length > 0)
				{
					bool flag2 = true;
					int num3 = 0;
					while (flag2)
					{
						int num4 = value3.IndexOf(",", num3);
						if (num4 == -1)
						{
							num4 = value3.Length;
							flag2 = false;
						}
						string strLinkId2 = value3.Substring(num3, num4 - num3);
						num3 = num4 + 1;
						CopyOneLinkToTag(strLinkId2);
					}
				}
				string text = HttpEncodingUtility.UrlPathEncode(SocialDataGlobal.GetThoughtsUrl(HttpContext.Current).AbsolutePath);
				string text2 = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.SocialThoughtsPage_Title));
				string text3 = string.Format(CultureInfo.InvariantCulture, "<a href='{0}'>{1}</a>", new object[2] { text, text2 });
				string format = SPHttpUtility.HtmlEncode(GetLocResourceString(LocStringId.QuickLinks_TagCreatedFromLink_MessageFormat));
				string text4 = string.Format(CultureInfo.InvariantCulture, "<span>{0}</span>", new object[1] { string.Format(CultureInfo.InvariantCulture, format, new object[1] { text3 }) });
				Controls.Add(new LiteralControl(text4));
			}
		}
	}

	protected override void RenderOneColumnTitle(int iColumn, StringBuilder sbReturn)
	{
		if (m_rgColumnDisplayNames == null || iColumn >= m_rgColumnDisplayNames.Length)
		{
			return;
		}
		_ = m_rgColumnURIs[iColumn];
		sbReturn.Append("<a title=\"");
		sbReturn.Append(HttpEncodingUtility.HtmlAttributeEncode(GetLocResourceString(LocStringId.QueryBase_SearchResultColumnTitle_ToolTip)));
		sbReturn.Append("\" href=\"javascript:SetSortMacroView('");
		sbReturn.Append(Convert.ToString(iColumn, NumberFormatInfo.CurrentInfo));
		if (m_sortCol == iColumn && m_sortDirection == SortDirection.Ascending)
		{
			sbReturn.Append("','" + 1 + "',null)");
		}
		else
		{
			sbReturn.Append("','" + 0 + "',null)");
		}
		sbReturn.Append("\">");
		if (m_rgColumnDisplayNames.Length > iColumn)
		{
			sbReturn.Append(SPHttpUtility.HtmlEncode(m_rgColumnDisplayNames[iColumn]));
		}
		if (iColumn == m_sortCol)
		{
			sbReturn.Append(" <img border=\"0\" ");
			if (m_sortDirection == SortDirection.Descending)
			{
				sbReturn.Append(" alt=\"" + HttpEncodingUtility.HtmlAttributeEncode(StringResourceManager.GetString(LocStringId.ListingSummaryWebPart_SortDirection_Descending_PropertyName)) + "\" src=\"");
				sbReturn.Append(SearchCommon.EncodeTrustedAttributeValueUrl(SafeGetResourceFileUrl(ResourceFileContext.SharedImage, "sortdown.gif")));
			}
			else
			{
				sbReturn.Append(" alt=\"" + HttpEncodingUtility.HtmlAttributeEncode(StringResourceManager.GetString(LocStringId.ListingSummaryWebPart_SortDirection_Ascending_PropertyName)) + "\" src=\"");
				sbReturn.Append(SearchCommon.EncodeTrustedAttributeValueUrl(SafeGetResourceFileUrl(ResourceFileContext.SharedImage, "sortup.gif")));
			}
			sbReturn.Append("\" />");
		}
		sbReturn.Append("</a>");
	}

	internal override string GenerateHtmlResultHeaderForItemIcon()
	{
		string text = SPHttpUtility.HtmlUrlAttributeEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "unchecka.gif"));
		if ((m_bShowDeleteButton || m_bShowEditButton) && m_nTotalMatches > 0)
		{
			return "<a href=\"javascript:Toggle();\" title=\"" + HttpEncodingUtility.HtmlAttributeEncode(StringResourceManager.GetString(LocStringId.UserProfileManage_CheckboxAll_AltText)) + "\"><img name=\"qcbToggleUsers\" border=0 id=\"qcbToggleUsers\"  alt=\"" + HttpEncodingUtility.HtmlAttributeEncode(StringResourceManager.GetString(LocStringId.UserProfileManage_CheckboxAll_AltText)) + "\"  src=\"" + text + "\"/></a>";
		}
		return string.Empty;
	}

	protected override void GenerateHtmlForRowColumn(DataRow oneDataRow, StringBuilder strbColumnHtml, int iColumn)
	{
		if (iColumn == 0)
		{
			string urlAttributeToEncode = oneDataRow["DAV:href"].ToString();
			strbColumnHtml.Append("<a accesskey=\"" + SearchCommon.GetLocResourceString(LocStringId.QueryBase_ItemRow_AccessKey) + "\" id=\"_t\" href=\"" + SPHttpUtility.HtmlUrlAttributeEncode(urlAttributeToEncode) + "\">");
			strbColumnHtml.Append(SPHttpUtility.HtmlEncode(oneDataRow[m_rgColumnURIs[iColumn]].ToString()));
			strbColumnHtml.Append("</a>");
		}
		else
		{
			base.GenerateHtmlForRowColumn(oneDataRow, strbColumnHtml, iColumn);
		}
	}

	protected override string GenerateMenuButtonHtmlForItem(DataRow oneDataRow, int iRow, string strHtmlInECB)
	{
		if (!ShowItemMenu)
		{
			return string.Empty;
		}
		HtmlMenuButton htmlMenuButton = new HtmlMenuButton();
		if (m_MenuQuickLinks == null)
		{
			CreateActionMenusTemplates();
		}
		htmlMenuButton.MenuID = m_MenuQuickLinks.ClientID;
		htmlMenuButton.ID = PrefixPartSpecificID(iRow.ToString(NumberFormatInfo.CurrentInfo));
		htmlMenuButton.ItemID = oneDataRow["LinkID"].ToString();
		htmlMenuButton.UseWSSMenu = true;
		htmlMenuButton.DisplayHtml = strHtmlInECB;
		htmlMenuButton.Parameters.Add("LinkID", oneDataRow["LinkID"].ToString());
		htmlMenuButton.Parameters.Add("Mode", m_LinkProvider.LinkMode);
		return htmlMenuButton.RenderAsHtml();
	}

	protected override string GenerateHtmlForItemIcon(DataRow oneDataRow, int iIndexOfItemInDataSet, int iIndexOfItemInGroup, string strElemIDPrefix)
	{
		if (!m_bShowDeleteButton && !m_bShowEditButton)
		{
			if (!ShowItemIcon)
			{
				return string.Empty;
			}
			return base.GenerateHtmlForItemIcon(oneDataRow, iIndexOfItemInDataSet, iIndexOfItemInGroup, strElemIDPrefix);
		}
		string text = oneDataRow["Title"].ToString();
		if (string.IsNullOrEmpty(text))
		{
			text = StringResourceManager.GetString(LocStringId.QuickLinks_Checkbox_Default_Title);
		}
		string text2 = "<td nowrap align='left' style='padding-left:2px;'><input align=middle type=checkbox name=\"qcbCheckedUsers\" value=\"" + HttpEncodingUtility.HtmlAttributeEncode(oneDataRow["LinkID"].ToString()) + "\" title=\"" + HttpEncodingUtility.HtmlAttributeEncode(text) + "\" onclick=\"ClearToggle();\" id=\"qcbCheckedUsers\"/></td>";
		string text3 = (m_bShowItemIcon ? ("<td width=\"100%\" align=right valign=middle>" + base.GenerateHtmlForItemIcon(oneDataRow, iIndexOfItemInDataSet, iIndexOfItemInGroup, strElemIDPrefix) + "</td>") : string.Empty);
		return "<table cellspacing=0 cellpadding=0 width=\"100%\"><tr>" + text2 + text3 + "</tr></table>";
	}

	protected override void CreateActionMenusTemplates()
	{
		if (!(SPServiceContext.Current == null))
		{
			base.RowHeight = 29;
			m_MenuQuickLinks = new HtmlMenu();
			Controls.Add(m_MenuQuickLinks);
			m_MenuQuickLinks.ID = m_strMenuID + UniqueID;
			HtmlMenuItem htmlMenuItem = new HtmlMenuItem();
			htmlMenuItem.ImageURL = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "edititem.gif");
			htmlMenuItem.ID = m_strEditID;
			htmlMenuItem.Parameters = "Mode,LinkID";
			htmlMenuItem.TargetURL = "QuickLinks.aspx";
			htmlMenuItem.Text = StringResourceManager.GetString(LocStringId.QuickLinks_EditECB_Text);
			m_MenuQuickLinks.MenuItems.Add(htmlMenuItem);
			if (ShowDeleteButton)
			{
				HtmlMenuItem htmlMenuItem2 = new HtmlMenuItem();
				htmlMenuItem2.ID = m_strDeleteID;
				htmlMenuItem2.TargetURL = "#";
				htmlMenuItem2.ImageURL = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "delitem.gif");
				htmlMenuItem2.ScriptFunc = "DeleteQuickLink";
				htmlMenuItem2.Parameters = "LinkID";
				htmlMenuItem2.Text = StringResourceManager.GetString(LocStringId.QuickLinks_DeleteECB_Text);
				m_MenuQuickLinks.MenuItems.Add(htmlMenuItem2);
			}
		}
	}

	public override void CreateCustomMenu()
	{
		base.CreateCustomMenu();
		string text = "\r\nfunction Custom_AddListMenuItems(menu, ctx)\r\n{\r\n  CAMOpt(menu, '" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.QuickLinks_EditECB_Text)) + "', 'EditQLItem();', '" + SPHttpUtility.EcmaScriptStringLiteralEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "edititem.gif")) + "');";
		if (ShowDeleteButton)
		{
			string text2 = text;
			text = text2 + "\r\n  CAMOpt(menu, '" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.QuickLinks_DeleteECB_Text)) + "','DeleteQuickLink();', '" + SPHttpUtility.EcmaScriptStringLiteralEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "delitem.gif")) + "');";
		}
		string text3 = text;
		text = text3 + "\r\n  return true;\r\n}\r\n\r\nfunction EditQLItem()\r\n{\r\n    document.location.href = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(HttpEncodingUtility.UrlPathEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWeb, "QuickLinks.aspx"))) + "?Mode=" + m_LinkProvider.LinkMode + "&LinkID=\" + currentItemID + \"\";\r\n}\r\n";
		SPPageContentManager.RegisterStartupScript(Page, GetType(), "__CustomMenu__", text);
	}

	internal override void PreRenderManagementControl()
	{
		if (SPServiceContext.Current == null)
		{
			return;
		}
		if (base.IncludeManagementControls)
		{
			if (ShowNewButton)
			{
				ToolBarButton toolBarButton = new ToolBarButton();
				if (string.IsNullOrEmpty(m_LinkProvider.CreateNewIconFile))
				{
					m_LinkProvider.CreateNewIconFile = "newitem.gif";
				}
				toolBarButton.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, m_LinkProvider.CreateNewIconFile);
				toolBarButton.AllowScriptInUrl = true;
				toolBarButton.NavigateUrl = "javascript:CreateNewQuickLink()";
				toolBarButton.Text = StringResourceManager.GetString(m_LinkProvider.CreateNewLocId);
				if (m_LinkProvider.CreateNewTooltipLocId.HasValue)
				{
					toolBarButton.ToolTip = StringResourceManager.GetString(m_LinkProvider.CreateNewTooltipLocId.Value);
				}
				toolBarButton.AccessKey = StringResourceManager.GetString(LocStringId.QuickLinks_NewLink_AccessKey);
				ToolBarSeparator child = new ToolBarSeparator();
				m_ctrlManagementToolBar.Controls.Add(toolBarButton);
				m_ctrlManagementToolBar.Controls.Add(child);
			}
			if (ShowSuggestButton && CanShowColleagueSuggestion())
			{
				ToolBarButton toolBarButton2 = new ToolBarButton();
				toolBarButton2.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "suggest_colleagues.png");
				toolBarButton2.AllowScriptInUrl = true;
				toolBarButton2.NavigateUrl = "javascript:ShowColleagueSuggestionPopup(true);";
				toolBarButton2.Text = StringResourceManager.GetString(LocStringId.QuickLinks_SuggestColleague_Text);
				toolBarButton2.AccessKey = StringResourceManager.GetString(LocStringId.QuickLinks_SuggestionLink_AccessKey);
				ToolBarSeparator child2 = new ToolBarSeparator();
				m_ctrlManagementToolBar.Controls.Add(toolBarButton2);
				m_ctrlManagementToolBar.Controls.Add(child2);
			}
			if (ShowEditButton)
			{
				ToolBarButton toolBarButton3 = new ToolBarButton();
				if (string.IsNullOrEmpty(m_LinkProvider.EditIconFile))
				{
					m_LinkProvider.EditIconFile = "edititem.gif";
				}
				toolBarButton3.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, m_LinkProvider.EditIconFile);
				toolBarButton3.AllowScriptInUrl = true;
				toolBarButton3.NavigateUrl = "javascript:EditQuickLinksMult();";
				toolBarButton3.Text = StringResourceManager.GetString(m_LinkProvider.EditLocId);
				toolBarButton3.ToolTip = StringResourceManager.GetString(m_LinkProvider.EditTooltipLocId);
				toolBarButton3.ID = "EditMult";
				toolBarButton3.AccessKey = StringResourceManager.GetString(LocStringId.QuickLinks_EditLink_AccessKey);
				ToolBarSeparator child3 = new ToolBarSeparator();
				m_ctrlManagementToolBar.Controls.Add(toolBarButton3);
				m_ctrlManagementToolBar.Controls.Add(child3);
			}
			if (ShowDeleteButton)
			{
				ToolBarButton toolBarButton4 = new ToolBarButton();
				if (string.IsNullOrEmpty(m_LinkProvider.RemoveIconFile))
				{
					m_LinkProvider.RemoveIconFile = "delitem.gif";
				}
				toolBarButton4.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, m_LinkProvider.RemoveIconFile);
				toolBarButton4.Text = StringResourceManager.GetString(m_LinkProvider.DeleteLocId);
				toolBarButton4.AccessKey = StringResourceManager.GetString(LocStringId.UserProfileManage_Delete_AccessKey);
				toolBarButton4.AllowScriptInUrl = true;
				toolBarButton4.ID = "DeleteMult";
				toolBarButton4.NavigateUrl = "javascript:DeleteQuickLinksMult();";
				ToolBarSeparator child4 = new ToolBarSeparator();
				m_ctrlManagementToolBar.Controls.Add(toolBarButton4);
				m_ctrlManagementToolBar.Controls.Add(child4);
			}
			if (ShowCopyToTagButton)
			{
				ToolBarButton toolBarButton5 = new ToolBarButton();
				toolBarButton5.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "SocialTag.png");
				toolBarButton5.Text = StringResourceManager.GetString(LocStringId.QuickLinks_CopyToTag_Caption);
				toolBarButton5.AccessKey = StringResourceManager.GetString(LocStringId.QuickLinks_CopyToTag_AccessKey);
				toolBarButton5.AllowScriptInUrl = true;
				toolBarButton5.ID = "CopyToTagMult";
				toolBarButton5.NavigateUrl = "javascript:CopyQuickLinksToTagMult();";
				ToolBarSeparator child5 = new ToolBarSeparator();
				m_ctrlManagementToolBar.Controls.Add(toolBarButton5);
				m_ctrlManagementToolBar.Controls.Add(child5);
			}
			Control ctrl = CreateToolBarDropDownListForGroupByControl();
			AddControlToManagementControl(ctrl);
			ToolBarCenterSpace ctrl2 = new ToolBarCenterSpace();
			AddControlToManagementControl(ctrl2);
			Control[] rgCtrls = CreateToolBarButtonForPagingControls();
			AddControlsToManagementControl(rgCtrls);
			if (m_ctrlManagementToolBar.Controls != null && m_ctrlManagementToolBar.Controls.Count <= 1)
			{
				m_ctrlManagementToolBar.Visible = false;
			}
		}
		else
		{
			base.PreRenderManagementControl();
		}
	}

	private static bool CanShowColleagueSuggestion()
	{
		int num = 15;
		UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
		UserProfileValueCollection userProfileValueCollection = userProfile["SPS-LastColleagueAdded"];
		DateTime dateTime = ((userProfileValueCollection.Count > 0) ? ((DateTime)userProfileValueCollection[0]) : DateTime.MinValue);
		DateTime dateTime2 = DateTime.UtcNow.AddDays(checked(-num));
		return dateTime <= dateTime2;
	}

	private void RegisterScript()
	{
		string text = SPHttpUtility.HtmlUrlAttributeEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "checkall.gif"));
		string text2 = SPHttpUtility.HtmlUrlAttributeEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "unchecka.gif"));
		string scriptLiteralToEncode = StringResourceManager.GetString(LocStringId.QuickLinks_NoneSelected_Text);
		StringBuilder stringBuilder = AcquireStringBuilder(1024);
		stringBuilder.Append("\r\n                function DeleteQuickLink() {\r\n                    var rv = confirm(\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(m_LinkProvider.DeleteOneLocId)) + "\");                \r\n\r\n                    if (rv) {\r\n                        " + m_strHiddenParamOneRef + ".value = currentItemID;\r\n                        " + m_strHiddenActionToPerformRef + ".value =  \"" + m_strDeleteOperation + "\";\r\n                        document.forms[0].submit();\r\n                    }\r\n                }\r\n                function EditQuickLinksMult() {\r\n                    cbAll = document.forms[0].qcbCheckedUsers;\r\n\r\n                    if (cbAll == null) {\r\n                        return;\r\n                    }\r\n\r\n                    var count = 0;\r\n                    var value = '';\r\n                    if (!cbAll.length) {\r\n                        if (cbAll.checked) {\r\n                            count++;\r\n                            value = cbAll.value;\r\n                        }\r\n                    }\r\n                    else {\r\n                        for (var i = 0; i < cbAll.length; i++) {\r\n                            if ((cbAll[i] != null) && (cbAll[i].checked)) {\r\n                                if (value == '') {\r\n                                    value = cbAll[i].value;\r\n                                }\r\n                                else {\r\n                                    value = value + ',' + cbAll[i].value;\r\n                                }\r\n                                count++;\r\n                            }\r\n                        }\r\n                    }\r\n\r\n                    if(count > 0)\r\n                    {\r\n                        var editUrl = '" + SPHttpUtility.EcmaScriptStringLiteralEncode("QuickLinksDialogForm.aspx?Mode=" + m_LinkProvider.LinkMode + "&LinkID") + "=' + value;\r\n                        ShowNewQuicklinkPopup(editUrl, PageRefreshOnDialogClose);  \r\n                    }\r\n                    else if (count == 0) {\r\n                        alert('" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "');\r\n                    }\r\n                }\r\n                function DeleteQuickLinksMult() {\r\n                    cbAll = document.forms[0].qcbCheckedUsers;\r\n\r\n                    if (cbAll == null) {\r\n                        return;\r\n                    }\r\n\r\n                    var count = 0;\r\n                    var value = '';\r\n                    if (!cbAll.length) {\r\n                        if (cbAll.checked) {\r\n                            count++;\r\n                            value = cbAll.value;\r\n                        }\r\n                    }\r\n                    else {\r\n                        for (var i = 0; i < cbAll.length; i++) {\r\n                            if ((cbAll[i] != null) && (cbAll[i].checked)) {\r\n                                if (value == '') {\r\n                                    value = cbAll.value;\r\n                                }\r\n                                else {\r\n                                    value = value + ',' + cbAll.value;\r\n                                }\r\n                                count++;\r\n                            }\r\n                        }\r\n                    }\r\n\r\n                    var rv = false;\r\n                    if (count == 1)\r\n                        rv = confirm(\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(m_LinkProvider.DeleteOneLocId)) + "\");                \r\n                    else if (count > 1)\r\n                        rv = confirm(\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(m_LinkProvider.DeleteMultipleLocId)) + "\");                \r\n                    else if (count == 0)\r\n                        alert('" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "');\r\n\r\n                    if (rv) {\r\n                        " + m_strHiddenParamOneRef + ".value = value;\r\n                        " + m_strHiddenActionToPerformRef + ".value =  \"" + m_strDeleteMultOperation + "\";\r\n                        document.forms[0].submit();\r\n                    }\r\n                }    \r\n                function CopyQuickLinksToTagMult() {\r\n                    cbAll = document.forms[0].qcbCheckedUsers;\r\n\r\n                    if (!cbAll) {\r\n                        return;\r\n                    }\r\n\r\n                    var count = 0;\r\n                    var value = '';\r\n                    if (!cbAll.length) {\r\n                        if (cbAll.checked) {\r\n                            count++;\r\n                            value = cbAll.value;\r\n                        }\r\n                    }\r\n                    else {\r\n                        for (var i = 0; i < cbAll.length; i++) {\r\n                            if ((cbAll[i] != null) && (cbAll[i].checked)) {\r\n                                if (value == '') {\r\n                                    value = cbAll.value;\r\n                                }\r\n                                else {\r\n                                    value = value + ',' + cbAll.value;\r\n                                }\r\n                                count++;\r\n                            }\r\n                        }\r\n                    }\r\n\r\n                    if(count > 0)\r\n                    {\r\n                        " + m_strHiddenParamOneRef + ".value = value;\r\n                        " + m_strHiddenActionToPerformRef + ".value =  \"" + m_strCopyToTagMultOperation + "\";\r\n                        document.forms[0].submit();\r\n                    }\r\n                    else if (count == 0) {\r\n                        alert('" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "');\r\n                    }\r\n                }    \r\n                function ClearToggle()\r\n                {\r\n                    cbToggle = document.getElementById('qcbToggleUsers');\r\n                    cbToggle.src = '" + text2 + "';\r\n                }\r\n                function Toggle()\r\n                {\r\n                    cbToggle = document.getElementById('qcbToggleUsers');\r\n                    if (cbToggle.src.indexOf('unchecka.gif') > 0) {\r\n                        cbToggle.src = '" + text + "';\r\n                        SetAll(true);\r\n                    }\r\n                    else {\r\n                        cbToggle.src = '" + text2 + "';\r\n                        SetAll(false);\r\n                    }\r\n                }                \r\n                function SetAll(bToggle)\r\n                {\r\n                    cbAll = document.forms[0].qcbCheckedUsers;\r\n                    if (!cbAll.length) {\r\n                        cbAll.checked = bToggle;\r\n                    }\r\n                    else {\r\n                        for (i = 0; i < cbAll.length; i++) {\r\n                            cbAll[i].checked = bToggle;\r\n                        }\r\n                    }\r\n                }\r\n");
		stringBuilder.Append("\r\n                        function SetSortMacroView(sortCol, sortDir, startAt)\r\n                        {\r\n                            if (null != sortCol){\r\n                                document.forms[0]." + m_strHiddenSortCol + ".value = sortCol;\r\n                            }\r\n                            if (null != sortDir)\r\n                            {\r\n                                document.forms[0]." + m_strHiddenSortDir + ".value = sortDir;\r\n                            }\r\n                            document.forms[0].submit();\r\n                            \r\n                        }\r\n                ");
		string text3 = "QuickLinksDialogForm.aspx";
		text3 = text3 + "?Mode=" + m_LinkProvider.LinkMode;
		string valueToEncode = ((m_LinkProvider.LinkMode.Equals("Person", StringComparison.OrdinalIgnoreCase) && CanShowColleagueSuggestion()) ? "ShowSuggestionOnDialogClose" : "PageRefreshOnDialogClose");
		stringBuilder.Append("\r\n                    function CreateNewQuickLink()\r\n                    {\r\n                        ShowNewQuicklinkPopup('" + SPHttpUtility.EcmaScriptStringLiteralEncode(text3) + "', " + SPHttpUtility.NoEncode(valueToEncode) + ");\r\n                    }\r\n            ");
		SPPageContentManager.RegisterHiddenField(Page, m_strHiddenActionToPerformName, "");
		SPPageContentManager.RegisterHiddenField(Page, m_strHiddenParamOneName, "");
		SPPageContentManager.RegisterHiddenField(Page, m_strHiddenSortCol, m_sortCol.ToString(NumberFormatInfo.CurrentInfo));
		Page page = Page;
		string strHiddenSortDir = m_strHiddenSortDir;
		int sortDirection = (int)m_sortDirection;
		SPPageContentManager.RegisterHiddenField(page, strHiddenSortDir, sortDirection.ToString(NumberFormatInfo.CurrentInfo));
		SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "QuickLinksResult" + UniqueID, stringBuilder.ToString());
		UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
		string scriptForQuicklinkPopup = QuickLinksBasePage.GetScriptForQuicklinkPopup(userProfile);
		SPPageContentManager.RegisterStartupScript(Page, GetType(), "__QLPopup_" + ClientID, scriptForQuicklinkPopup);
		ReleaseStringBuilder(stringBuilder);
	}
}
