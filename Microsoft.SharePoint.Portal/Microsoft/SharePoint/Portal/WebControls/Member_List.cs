using System;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Portal.UserProfiles.AdminUI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class Member_List : QueryResultBase
{
	private const string strUseSSLCheckImage = "Check2.gif";

	private const string strViewImage = "detail.gif";

	private const string strEditImage = "edit.gif";

	private const string strDeleteImage = "delete.gif";

	private const string strECBIcon = "editicon.gif";

	private const string strMenuID = "EditMenu";

	public const string RedirectWithPageInfo = "RedirectWithPageInfo";

	public const string RestartNumberingAndSubmit = "RestartNumberingAndSubmit";

	private const string m_csRestartPagingEvent = "Go";

	public TextBoxLoc TxtStartsWith;

	public DropDownListLoc ListSearchBy;

	internal HtmlMenu Menu;

	internal int m_iCount;

	internal string m_sGoToECBGuid;

	public Member_List()
	{
		base.OnlyShowUpUnderPortalSite = true;
		IsAdminContextOnly = true;
		base.HasOwnQueryContext = true;
		base.SupportActionsMenu = true;
		base.SupportGroupBy = false;
		base.SupportSortBy = false;
		base.SupportItemIcon = false;
		base.SupportPaging = true;
		base.AdvancedPagingControlMode = 2;
		SupportQueryTime = false;
		base.IncludeManagementControls = true;
		SupportShowHideDetail = false;
		base.ColumnNumberForEachItem = 3;
		base.ColumnDisplayNames = StringResourceManager.GetString(LocStringId.AudienceMemb_AcctNameCol_Text) + "; ";
		base.ColumnDisplayNames = base.ColumnDisplayNames + StringResourceManager.GetString(LocStringId.AudienceMemb_PrefNameCol_Text) + "; ";
		base.ColumnDisplayNames = base.ColumnDisplayNames + StringResourceManager.GetString(LocStringId.AudienceMemb_EmailCol_Text) + "; ";
		base.ColumnWidths = "33%;33%;33%";
		base.FixLayout = false;
		base.SpacingStyleSheetID = 42;
		base.ColumnURIs = string.Copy(base.ColumnDisplayNames);
		base.LocIdForNoResults = LocStringId.AudienceList_NoResults_Text;
		base.UseAlternatingColors = true;
	}

	protected override object IssueQuery(string strQuery, int startRowIndex, int endRowIndex)
	{
		string valueCheckType = SPRequestParameterUtility.GetValueCheckType<Guid>(Page.Request, "AudienceGuid");
		AudienceManager currentAudienceManager = ProfileAdminPage.CurrentAudienceManager;
		AudienceCollection audiences = currentAudienceManager.Audiences;
		Microsoft.Office.Server.Audience.Audience audience = audiences[new Guid(valueCheckType)];
		if (audience == null)
		{
			Visible = false;
			throw new Exception(StringResourceManager.GetString(LocStringId.AudienceRuleList_Error_InvalidGuid));
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = ProfileAdminPage.CurrentApplicationProxy.GetProfileDatabaseSqlSession(ProfileAdminPage.CurrentPartitionId, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "Orgle_SearchMember");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = ProfileAdminPage.CurrentPartitionId;
		sqlCommand.Parameters.Add("@OrgleId", SqlDbType.UniqueIdentifier).Value = new Guid(valueCheckType);
		bool flag = false;
		bool flag2 = false;
		bool flag3 = false;
		switch (ListSearchBy.SelectedValue)
		{
		case "AccountName":
			flag = true;
			break;
		case "PreferredName":
			flag2 = true;
			break;
		case "Email":
			flag3 = true;
			break;
		}
		sqlCommand.Parameters.Add("@bAccountName", SqlDbType.Bit).Value = (flag ? 1 : 0);
		sqlCommand.Parameters.Add("@bPreferredName", SqlDbType.Bit).Value = (flag2 ? 1 : 0);
		sqlCommand.Parameters.Add("@bEmail", SqlDbType.Bit).Value = (flag3 ? 1 : 0);
		sqlCommand.Parameters.Add("@SearchString", SqlDbType.NVarChar, 250).Value = UserProfileGlobal.SafeSqlLikeClauseLiteral(TxtStartsWith.Text, encodeApostrophe: false);
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@TotalRowCount", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.Output;
		DataSet dataSet = new DataSet();
		profileDatabaseSqlSession.Fill(dataSet, sqlCommand);
		if (sqlParameter.Value != null && sqlParameter.Value != DBNull.Value)
		{
			m_iCount = (int)sqlParameter.Value;
		}
		return dataSet;
	}

	protected override void OnPreRender(object sender, EventArgs e)
	{
		m_sGoToECBGuid = SPRequestParameterUtility.GetValue<string>(Page.Request, "?guid=".Substring(1, checked("?guid=".Length - 2)));
		SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "__RedirectWithPageInfo__", strJS_RedirectWithPagingInfo());
		SPPageContentManager.RegisterStartupScript(Page, GetType(), "__MemberFocus__", strJS_ScriptSetFocus());
		SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "__RestartNumberingAndSubmit__", strJS_RestartNumberingAndSubmit());
		base.OnPreRender(sender, e);
	}

	protected override void GenerateHtmlForRowColumn(DataRow oneDataRow, StringBuilder strColumnHtml, int iColumn)
	{
		switch (iColumn)
		{
		case 0:
			if (Convert.IsDBNull(oneDataRow[1]))
			{
				strColumnHtml.Append(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.Audience_NotAvail_Text)));
			}
			else
			{
				strColumnHtml.Append(SPHttpUtility.HtmlEncode(oneDataRow[1].ToString()));
			}
			break;
		case 1:
			if (Convert.IsDBNull(oneDataRow[2]))
			{
				strColumnHtml.Append(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.Audience_NotAvail_Text)));
			}
			else
			{
				strColumnHtml.Append(SPHttpUtility.HtmlEncode(oneDataRow[2].ToString()));
			}
			break;
		case 2:
			if (Convert.IsDBNull(oneDataRow[3]))
			{
				strColumnHtml.Append(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.Audience_NotAvail_Text)));
			}
			else
			{
				strColumnHtml.Append(SPHttpUtility.HtmlEncode(oneDataRow[3].ToString()));
			}
			break;
		}
	}

	protected override void CreateActionMenusTemplates()
	{
		if (base.SupportActionsMenu)
		{
			Menu = new HtmlMenu();
			Controls.Add(Menu);
			Menu.ID = "EditMenu";
			HtmlMenuItem htmlMenuItem = new HtmlMenuItem();
			htmlMenuItem.ImageURL = HttpEncodingUtility.UrlPathEncode(ResourceFilePath.SharedImageUrl("detail.gif"));
			htmlMenuItem.Parameters = "Guid";
			htmlMenuItem.ID = "ViewAud" + UniqueID;
			htmlMenuItem.TargetURL = UserProfileGlobal.GetUserProfileURL(string.Empty, string.Empty);
			htmlMenuItem.Text = StringResourceManager.GetString(LocStringId.AudienceMemb_MenuView_Caption);
			Menu.MenuItems.Add(htmlMenuItem);
			htmlMenuItem = new HtmlMenuItem();
			htmlMenuItem.ImageURL = HttpEncodingUtility.UrlPathEncode(ResourceFilePath.SharedImageUrl("edit.gif"));
			htmlMenuItem.Parameters = "Guid";
			htmlMenuItem.ID = "EditAud" + UniqueID;
			htmlMenuItem.ScriptFunc = "RedirectWithPageInfo";
			htmlMenuItem.TargetURL = "ProfAdminEdit.aspx";
			htmlMenuItem.Text = StringResourceManager.GetString(LocStringId.AudienceMemb_MenuEdit_Caption);
			Menu.MenuItems.Add(htmlMenuItem);
		}
	}

	protected override string GenerateMenuButtonHtmlForItem(DataRow row, int iRow, string strHtmlInECB)
	{
		if (!base.SupportActionsMenu)
		{
			return string.Empty;
		}
		HtmlMenuButton htmlMenuButton = new HtmlMenuButton();
		htmlMenuButton.ID = PrefixPartSpecificID(row[0].ToString());
		htmlMenuButton.Text = strHtmlInECB;
		htmlMenuButton.MenuID = Menu.ClientID;
		htmlMenuButton.Parameters.Add("Guid", row[0].ToString());
		return htmlMenuButton.RenderAsHtml();
	}

	internal override void RetrieveCurPageInfo(bool bGoClicked)
	{
		string value = SPRequestParameterUtility.GetValue<string>(Page.Request, "MemPage");
		if (!Page.IsPostBack && value != null && value.Trim().Length > 0)
		{
			SetCurrentPageNumber(SPRequestParameterUtility.GetValue<int?>(Page.Request, "MemPage", NumberFormatInfo.CurrentInfo, SPRequestParameterSource.QueryString, 0).Value);
		}
		else
		{
			base.RetrieveCurPageInfo(bGoClicked);
		}
	}

	private string strJS_RedirectWithPagingInfo()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		stringBuilder.Append("\r\n                function " + SPHttpUtility.NoEncode("RedirectWithPageInfo") + "(guid)\r\n                {\r\n                    window.navigate('" + SPHttpUtility.EcmaScriptStringLiteralEncode(HttpEncodingUtility.UrlPathEncode("ProfAdminEdit.aspx")) + "?guid=' + escape(guid) + '&" + SPHttpUtility.UrlKeyValueEncode("ReturnUrl") + "=" + SPHttpUtility.EcmaScriptStringLiteralEncode(HttpEncodingUtility.UrlPathEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWebAndTenantCheck, "Audience_MemberList.aspx")) + "?" + SPHttpUtility.UrlKeyValueEncode("AudienceGUID", SPRequestParameterUtility.GetValue<string>(Page.Request, "AudienceGUID")) + "&" + SPHttpUtility.UrlKeyValueEncode("MemPage", m_curPageNumber.ToString(NumberFormatInfo.CurrentInfo))) + "');\r\n                }\r\n            ");
		return stringBuilder.ToString();
	}

	private string strJS_RestartNumberingAndSubmit()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		stringBuilder.Append("\r\n                function " + SPHttpUtility.NoEncode("RestartNumberingAndSubmit") + "()\r\n                {\r\n                    document.forms[0]." + SPHttpUtility.NoEncode(m_strWhoFiredEventHiddenCtrlName) + ".value = '" + SPHttpUtility.EcmaScriptStringLiteralEncode("Go") + "';\r\n                    document.forms[0].submit();\r\n                }\r\n            ");
		return stringBuilder.ToString();
	}

	private string strJS_ScriptSetFocus()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		stringBuilder.Append("\r\n\t\t\t\t\tGoToECBGuid = '" + SPHttpUtility.EcmaScriptStringLiteralEncode((m_sGoToECBGuid == null) ? "" : m_sGoToECBGuid) + "';\r\n\t\t\t\t\tif (GoToECBGuid != null)\r\n\t\t\t\t\t{\r\n\t\t\t\t\t\tECBmenu = document.all.item('SPSQRB' + GoToECBGuid);\r\n\t\t\t\t\t\tif (null != ECBmenu) ECBmenu.focus();\r\n\t\t\t\t\t}\r\n\t\t\t");
		return stringBuilder.ToString();
	}

	protected override int GetTotalMatchingItemNum()
	{
		return m_iCount;
	}
}
