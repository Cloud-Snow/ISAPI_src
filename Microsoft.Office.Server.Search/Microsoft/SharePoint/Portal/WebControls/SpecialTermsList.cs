using System;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Search;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SpecialTermsList : QueryResultBase, INamingContainer
{
	private const int cTotalEntries = 50;

	private const int MAX_CHARS_IN_COLUMN = 88;

	private const string m_csTextBoxEnterScriptName = "OTBEK";

	private static char[] s_split = new char[1] { '?' };

	private Keywords specialTermManager;

	private string m_OnInitError;

	private DropDownList m_ddl;

	private TextBox m_tb;

	private Button m_btn;

	private int m_iStartAt = 1;

	private int m_iNextStartAt = -1;

	private int m_iRows;

	private KeywordView m_iView;

	private KeywordFilter m_iFilter;

	private string m_keyword;

	private HtmlMenuLoc m_menu;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public SpecialTermsList()
	{
		try
		{
			ChromeType = PartChromeType.None;
			base.HasOwnQueryContext = true;
			base.SupportSortBy = false;
			base.SupportActionsMenu = true;
			base.SupportItemIcon = false;
			base.ColumnDisplayNames = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_KeywordColumn_Text) + "; " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_BestBetsColumn_Text) + "; " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_SynonymsColumn_Text) + "; " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_ContactColumn_Text) + "; " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_EndDateColumn_Text) + "; ";
			base.ColumnURIs = "Keyword;BestBets;Synonyms;Contact;Date";
			base.ColumnWidths = "20%, 30%, 30%, 10%, 10%";
			base.FixLayout = false;
			RowNumberForEachItem = 1;
			base.ColumnNumberForEachItem = 5;
			base.OpenNewWindowForMatchingItems = false;
			base.TextForNoResults = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_NoResults_Text);
			base.AdvancedPagingControlMode = 3;
			ChromeType = PartChromeType.None;
			base.ResultListID = "SpecialTermList";
			base.IncludeManagementControls = true;
			base.SupportItemIcon = false;
			base.IsItemIconClickable = false;
			m_iView = KeywordView.AllKeywords;
			m_iFilter = KeywordFilter.Keyword;
		}
		catch (UnauthorizedAccessException ex)
		{
			SPUtility.HandleAccessDenied(ex);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected override void OnInit(object sender, EventArgs e)
	{
		try
		{
			string uriString = null;
			SPWeb web = SPContext.Current.Web;
			if (web != null)
			{
				uriString = web.Url;
			}
			specialTermManager = new Keywords((SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current), new Uri(uriString));
		}
		catch (UnauthorizedAccessException ex)
		{
			SPUtility.HandleAccessDenied(ex);
			return;
		}
		string text = null;
		try
		{
			text = "ft";
			if (Page.Request.QueryString[text] != null)
			{
				int num = Convert.ToInt32(Page.Request.QueryString[text], NumberFormatInfo.CurrentInfo);
				if (num < 0 || num >= 5)
				{
					throw new ArgumentException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_ViewNotValid_Text));
				}
				m_iFilter = (KeywordFilter)num;
			}
			text = "k";
			if (Page.Request.QueryString[text] != null)
			{
				m_keyword = Page.Request.QueryString[text];
			}
			text = "v";
			if (Page.Request.QueryString[text] != null)
			{
				int num2 = Convert.ToInt32(Page.Request.QueryString[text], NumberFormatInfo.CurrentInfo);
				if (num2 < 0 || num2 >= 3)
				{
					throw new ArgumentException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_ViewNotValid_Text));
				}
				m_iView = (KeywordView)num2;
				switch (m_iView)
				{
				case KeywordView.ExpiredKeywords:
					base.TextForNoResults = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_ExpiredNoResults_Text);
					break;
				case KeywordView.ReviewKeywords:
					base.TextForNoResults = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_ReviewNoResults_Text);
					break;
				}
			}
			text = "start";
			if (Page.Request.QueryString[text] != null)
			{
				int num3 = Convert.ToInt32(Page.Request.QueryString[text], NumberFormatInfo.CurrentInfo);
				if (num3 < 0)
				{
					throw new ArgumentException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_StartAtNotValid_Text));
				}
				m_iStartAt = num3;
			}
		}
		catch
		{
			m_OnInitError = string.Format(CultureInfo.CurrentCulture, "Invalid value in URL for \"{0}\" parameter.", new object[1] { text });
		}
		base.OnInit(sender, e);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		Table table = new Table();
		Controls.Add(table);
		table.Attributes.Add("class", "ms-sbtablealt ms-sbtable-ex");
		TableRow tableRow = new TableRow();
		tableRow.Attributes.Add("class", "ms-sbrow");
		table.Rows.Add(tableRow);
		TableCell tableCell = new TableCell();
		tableCell.Attributes.Add("class", "ms-sbcellnoborder ms-sbplainwithborder");
		LabelLoc labelLoc = new LabelLoc();
		labelLoc.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_FilterHeading_Text);
		tableRow.Cells.Add(tableCell);
		tableCell.Controls.Add(labelLoc);
		labelLoc.EnableViewState = false;
		labelLoc.BorderWidth = 0;
		tableRow = new TableRow();
		tableRow.Attributes.Add("class", "ms-sbrow");
		table.Rows.Add(tableRow);
		m_ddl = new DropDownList();
		tableCell = new TableCell();
		tableCell.Attributes.Add("class", "ms-sbcellnoborder ms-sbtext");
		tableRow.Cells.Add(tableCell);
		m_ddl.AutoPostBack = false;
		m_ddl.Attributes.Add("class", "ms-sbplainwithborder");
		m_ddl.EnableViewState = false;
		m_ddl.ID = PrefixPartSpecificID("FilterDD");
		m_ddl.ToolTip = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_DD_ToolTip);
		tableCell.Controls.Add(m_ddl);
		tableCell.Width = Unit.Percentage(5.0);
		AddItemsToDropDown();
		tableCell = new TableCell();
		tableCell.Attributes.Add("class", "ms-sbcellnoborder ms-sbplainwithborder");
		LabelLoc labelLoc2 = new LabelLoc();
		labelLoc2.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_Contains_Text);
		tableRow.Cells.Add(tableCell);
		tableCell.Width = Unit.Percentage(5.0);
		tableCell.Style.Add("white-space", "nowrap");
		tableCell.Controls.Add(labelLoc2);
		labelLoc2.EnableViewState = false;
		labelLoc2.BorderWidth = 0;
		tableCell = new TableCell();
		tableCell.Attributes.Add("class", "ms-sbcellnoborder");
		tableCell.VerticalAlign = VerticalAlign.Top;
		tableRow.Cells.Add(tableCell);
		m_tb = new TextBox();
		m_tb.Width = Unit.Percentage(100.0);
		m_tb.MaxLength = 2048;
		m_tb.Attributes.Add("class", "ms-sbplainwithborder");
		m_tb.ToolTip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchBox_KeywordTextBoxToolTip_Text);
		tableCell.Controls.Add(m_tb);
		tableCell.Width = Unit.Percentage(60.0);
		m_tb.ID = PrefixPartSpecificID("InputText");
		m_tb.Attributes.Add("onkeypress", string.Format(CultureInfo.CurrentCulture, "javascript:return {0}(event);", new object[1] { PrefixPartSpecificID("OTBEK") }));
		m_tb.EnableViewState = false;
		if (m_keyword != null && m_keyword.Length != 0)
		{
			m_tb.Text = m_keyword;
		}
		tableCell = new TableCell();
		m_btn = new Button();
		m_btn.CausesValidation = false;
		m_btn.Text = "  " + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_Search_Text) + "  ";
		m_btn.ToolTip = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_Search_Text);
		m_btn.AccessKey = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchBox_SearchButton_AccessKey);
		CURLBuilder cURLBuilder = new CURLBuilder(GetCurrentPageUrl().ToString().Split(s_split)[0]);
		cURLBuilder.SetParam("v", Convert.ToString((int)m_iView, NumberFormatInfo.CurrentInfo));
		m_btn.Attributes.Add("onclick", string.Format(CultureInfo.CurrentCulture, "return SetSpecialTermFilters('{0}','{1}','{2}');", new object[3] { m_tb.ClientID, m_ddl.ClientID, cURLBuilder.URL }));
		tableCell.Controls.Add(m_btn);
		tableCell.Width = Unit.Percentage(5.0);
		tableRow.Cells.Add(tableCell);
		tableCell = new TableCell();
		tableCell.Controls.Add(m_btn);
		tableCell.Width = Unit.Percentage(20.0);
		tableRow.Cells.Add(tableCell);
		tableRow = new TableRow();
		tableRow.Attributes.Add("class", "ms-sbrow");
		table.Rows.Add(tableRow);
		tableCell = new TableCell();
		ImageLoc imageLoc = new ImageLoc();
		imageLoc.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "blank.gif");
		tableCell.Controls.Add(imageLoc);
		tableRow.Cells.Add(tableCell);
		base.CreateChildControls();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="iColumn"></param>
	/// <param name="sbReturn"></param>
	protected override void RenderOneColumnTitle(int iColumn, StringBuilder sbReturn)
	{
		if (iColumn == 4)
		{
			if (m_iView != KeywordView.ReviewKeywords)
			{
				sbReturn.Append(SPHttpUtility.HtmlEncode(m_rgColumnDisplayNames[iColumn]));
			}
			else
			{
				sbReturn.Append(SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_ReviewDateColumn_Text)));
			}
			sbReturn.Append(" <img border=\"0\"  alt=\"Ascending\" src=\"");
			sbReturn.Append(Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeTrustedAttributeValueUrl(SafeGetResourceFileUrl(ResourceFileContext.SharedImage, "sortdown.gif")));
			sbReturn.Append("\">");
		}
		else
		{
			base.RenderOneColumnTitle(iColumn, sbReturn);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected override void CreateActionMenusTemplates()
	{
		SpecialTermActionHandler specialTermActionHandler = new SpecialTermActionHandler();
		specialTermActionHandler.ID = "SpecialTermActionHandler";
		Controls.Add(specialTermActionHandler);
		m_menu = new HtmlMenuLoc();
		Controls.Add(m_menu);
		m_menu.ID = "mnuSpecialTerm";
		HtmlMenuItemLoc htmlMenuItemLoc = new HtmlMenuItemLoc();
		htmlMenuItemLoc.ID = "itmSpecialTermProperties";
		htmlMenuItemLoc.ImageURL = ResourceFilePath.SharedImageUrl("EditItem.gif");
		specialTermActionHandler.HookupMenuItemToAction(htmlMenuItemLoc, "edit");
		htmlMenuItemLoc.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchAdminAction_Edit_Label);
		m_menu.MenuItems.Add(htmlMenuItemLoc);
		htmlMenuItemLoc = new HtmlMenuItemLoc();
		htmlMenuItemLoc.ID = "itmDelete";
		htmlMenuItemLoc.ImageURL = ResourceFilePath.SharedImageUrl("delete.gif");
		specialTermActionHandler.HookupMenuItemToAction(htmlMenuItemLoc, "delete");
		htmlMenuItemLoc.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchAdminAction_Delete_Label);
		m_menu.MenuItems.Add(htmlMenuItemLoc);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="oneDataRow"></param>
	/// <param name="iRow"></param>
	/// <param name="strHtmlInECB"></param>
	protected override string GenerateMenuButtonHtmlForItem(DataRow oneDataRow, int iRow, string strHtmlInECB)
	{
		HtmlMenuButtonLoc htmlMenuButtonLoc = new HtmlMenuButtonLoc();
		htmlMenuButtonLoc.ID = "ecb" + iRow;
		htmlMenuButtonLoc.MenuID = m_menu.ClientID;
		htmlMenuButtonLoc.ClickThruURL = "Keyword.aspx?k=" + SPHttpUtility.UrlKeyValueEncode((string)oneDataRow["Keyword"]);
		htmlMenuButtonLoc.Text = (string)oneDataRow["Keyword"];
		htmlMenuButtonLoc.Parameters.Add("Mode", "properties");
		htmlMenuButtonLoc.Parameters.Add("SpecialTermKeyword", HttpUtility.UrlEncode((string)oneDataRow["Keyword"]));
		return htmlMenuButtonLoc.RenderAsHtml();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		string key = PrefixPartSpecificID("SpecialTermScripts");
		if (!Page.ClientScript.IsClientScriptBlockRegistered(key))
		{
			StringBuilder stringBuilder = new StringBuilder(1024);
			stringBuilder.Append("\r\n<script language=\"javascript\">\r\nfunction ");
			stringBuilder.Append(PrefixPartSpecificID("OTBEK"));
			stringBuilder.Append("(event1) { \r\n  \r\n    ");
			stringBuilder.Append(IsIE5Plus ? "var kCode = String.fromCharCode(event1.keyCode);\r\n    if(kCode == \"\\n\" || kCode == \"\\r\")" : "if((event1.which == 10) || (event1.which == 13))");
			stringBuilder.Append("{   \r\n                var goButton =  document.getElementById('");
			stringBuilder.Append(m_btn.ClientID);
			stringBuilder.Append("');\r\n                goButton.click();\r\n                return false;\r\n    }                    \r\n    }   \r\n     function _spBodyOnLoad()\r\n     {\r\n          document.forms[0].elements['" + m_tb.ClientID + "'].focus();\r\n     }\r\n\r\n</script>");
			Page.ClientScript.RegisterClientScriptBlock(GetType(), key, stringBuilder.ToString());
		}
		base.OnPreRender(e);
	}

	internal override void PreRenderManagementControl()
	{
		ToolBarButton toolBarButton = new ToolBarButton();
		toolBarButton.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "newitem.gif");
		toolBarButton.NavigateUrl = "Keyword.aspx";
		toolBarButton.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_Add_Text);
		toolBarButton.ToolTip = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_Add_Text);
		ToolBarButton toolBarButton2 = new ToolBarButton();
		toolBarButton2.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "refresh.gif");
		toolBarButton2.AllowScriptInUrl = true;
		toolBarButton2.NavigateUrl = "javascript:location.reload(true);";
		toolBarButton2.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.OWAWebPart_Refresh_Text);
		toolBarButton2.ToolTip = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.OWAWebPart_Refresh_Text);
		m_ctrlManagementToolBar.Controls.Add(toolBarButton);
		m_ctrlManagementToolBar.Controls.Add(new ToolBarSeparator());
		m_ctrlManagementToolBar.Controls.Add(toolBarButton2);
		ToolBarCenterSpace child = new ToolBarCenterSpace();
		m_ctrlManagementToolBar.Controls.Add(child);
		bool isUICultureRTL = SiteInfo.IsUICultureRTL;
		CURLBuilder cURLBuilder = new CURLBuilder(GetCurrentPageUrl().Split(s_split)[0]);
		cURLBuilder.CopyAllParams();
		if (m_iStartAt > 1)
		{
			string iD = GenerateHtmlElementID("_pprev");
			ToolBarButton toolBarButton3 = new ToolBarButton();
			toolBarButton3.ImageAlignment = ToolBarButtonImageAlignment.Left;
			toolBarButton3.ID = iD;
			toolBarButton3.ToolTipLocId = LocStringId.QueryBase_PeviousPage_Tooltip;
			int num = ((m_iStartAt <= 50) ? 1 : (m_iStartAt - 50));
			toolBarButton3.ImageUrl = SafeGetResourceFileUrl(ResourceFileContext.SharedImage, isUICultureRTL ? "pnexton.gif" : "pprevon.gif");
			toolBarButton3.AllowScriptInUrl = false;
			cURLBuilder.SetParam("start", Convert.ToString(num, CultureInfo.CurrentCulture));
			toolBarButton3.NavigateUrl = cURLBuilder.URL;
			m_ctrlManagementToolBar.Controls.Add(toolBarButton3);
		}
		if (m_iRows > 0)
		{
			ToolBarLabel toolBarLabel = new ToolBarLabel();
			toolBarLabel.Text = Convert.ToString(m_iStartAt, NumberFormatInfo.CurrentInfo) + " - " + Convert.ToString(m_iStartAt + m_iRows - 1, NumberFormatInfo.CurrentInfo);
			m_ctrlManagementToolBar.Controls.Add(toolBarLabel);
		}
		if (m_iNextStartAt > 0)
		{
			string iD2 = GenerateHtmlElementID("_pnext");
			ToolBarButton toolBarButton4 = new ToolBarButton();
			toolBarButton4.ID = iD2;
			toolBarButton4.ImageAlignment = ToolBarButtonImageAlignment.Right;
			toolBarButton4.ToolTipLocId = LocStringId.QueryBase_NextPage_Tooltip;
			toolBarButton4.ImageUrl = SafeGetResourceFileUrl(ResourceFileContext.SharedImage, isUICultureRTL ? "pprevon.gif" : "pnexton.gif");
			toolBarButton4.AllowScriptInUrl = false;
			cURLBuilder.SetParam("start", Convert.ToString(m_iNextStartAt, NumberFormatInfo.CurrentInfo));
			toolBarButton4.NavigateUrl = cURLBuilder.URL;
			m_ctrlManagementToolBar.Controls.Add(toolBarButton4);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="strQuery"></param>
	/// <param name="startRowIndex"></param>
	/// <param name="endRowIndex"></param>
	protected override object IssueQuery(string strQuery, int startRowIndex, int endRowIndex)
	{
		if (m_OnInitError != null)
		{
			m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Fatal, m_OnInitError);
			throw new ArgumentException(m_OnInitError);
		}
		try
		{
			KeywordCollection filteredKeywords = specialTermManager.GetFilteredKeywords(m_iView, m_iFilter, m_keyword);
			DataSet dataSet = ConvertSpecialTermCollectionToDataSet(filteredKeywords);
			m_iRows = dataSet.Tables[0].Rows.Count;
			return dataSet;
		}
		catch (Exception ex)
		{
			m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Fatal, ex.Message);
			throw;
		}
	}

	private static string GetCurrentPageUrl()
	{
		return StringUtils.ConcatUrls(SPContext.Current.Web.ServerRelativeUrl, "/_layouts/listkeywords.aspx");
	}

	private DataSet ConvertSpecialTermCollectionToDataSet(KeywordCollection stc)
	{
		DataSet dataSet = new DataSet();
		DataTable dataTable = new DataTable();
		dataSet.Tables.Add(dataTable);
		DataColumn column = new DataColumn("Keyword");
		dataTable.Columns.Add(column);
		column = new DataColumn("BestBets");
		dataTable.Columns.Add(column);
		column = new DataColumn("Synonyms");
		dataTable.Columns.Add(column);
		column = new DataColumn("Contact");
		dataTable.Columns.Add(column);
		column = new DataColumn("Date");
		dataTable.Columns.Add(column);
		int num = 0;
		m_iRows = 0;
		SPWeb web = SPContext.GetContext(HttpContext.Current).Web;
		foreach (Keyword item in stc)
		{
			num++;
			if (num < m_iStartAt)
			{
				continue;
			}
			if (m_iRows + 1 > 50)
			{
				m_iNextStartAt = num;
				break;
			}
			m_iRows++;
			DataRow dataRow = dataTable.NewRow();
			StringBuilder stringBuilder = new StringBuilder();
			StringBuilder stringBuilder2 = new StringBuilder();
			bool flag = true;
			bool flag2 = true;
			foreach (BestBet bestBet in item.BestBets)
			{
				if (!flag)
				{
					stringBuilder.Append(";");
				}
				else
				{
					flag = false;
				}
				if (bestBet.Title != null)
				{
					stringBuilder.Append(bestBet.Title);
				}
				else
				{
					stringBuilder.Append("[null]");
				}
				if (stringBuilder.Length > 88)
				{
					stringBuilder.Length = 88;
					stringBuilder.Append("...");
					break;
				}
			}
			foreach (Synonym synonym in item.Synonyms)
			{
				if (!flag2)
				{
					stringBuilder2.Append(";");
				}
				else
				{
					flag2 = false;
				}
				stringBuilder2.Append(synonym.Term);
				if (stringBuilder2.Length > 88)
				{
					stringBuilder2.Length = 88;
					stringBuilder2.Append("...");
					break;
				}
			}
			dataRow["Keyword"] = item.Term;
			dataRow["BestBets"] = stringBuilder.ToString();
			dataRow["Synonyms"] = stringBuilder2.ToString();
			dataRow["Contact"] = item.Contact;
			if (m_iView != KeywordView.ReviewKeywords)
			{
				if (item.EndDate.Date != DateTime.MaxValue.Date)
				{
					dataRow["Date"] = SPUtility.FormatDate(web, item.EndDate, SPDateFormat.DateTime);
				}
				else
				{
					dataRow["Date"] = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_NeverExpires_Text);
				}
			}
			else
			{
				dataRow["Date"] = SPUtility.FormatDate(web, item.ReviewDate, SPDateFormat.DateTime);
			}
			dataTable.Rows.Add(dataRow);
		}
		return dataSet;
	}

	private void AddItemsToDropDown()
	{
		ListItem item = new ListItem(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_FilterKeyword_Text), Convert.ToString(0, NumberFormatInfo.CurrentInfo));
		ListItem item2 = new ListItem(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_FilterSynonyms_Text), Convert.ToString(1, NumberFormatInfo.CurrentInfo));
		ListItem item3 = new ListItem(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_FilterBBTitle_Text), Convert.ToString(2, NumberFormatInfo.CurrentInfo));
		ListItem item4 = new ListItem(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_FilterBBUrl_Text), Convert.ToString(3, NumberFormatInfo.CurrentInfo));
		ListItem item5 = new ListItem(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SpecialTermList_FilterContact_Text), Convert.ToString(4, NumberFormatInfo.CurrentInfo));
		m_ddl.Items.Add(item);
		m_ddl.Items.Add(item2);
		m_ddl.Items.Add(item3);
		m_ddl.Items.Add(item4);
		m_ddl.Items.Add(item5);
		m_ddl.SelectedIndex = (int)m_iFilter;
	}
}
