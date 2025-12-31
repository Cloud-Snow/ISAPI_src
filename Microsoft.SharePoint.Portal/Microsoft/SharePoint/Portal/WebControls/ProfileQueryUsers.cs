using System;
using System.Collections;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Administration;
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
public class ProfileQueryUsers : QueryResultBase
{
	internal const int profileStyleSheetID = 42;

	private const string strNewButton = "btnNew";

	private const string strViewList = "ddlView";

	private const string strDeleteButton = "btnDelete";

	internal const string strCheckboxName = "cbCheckedUsers";

	private const string strToggleboxName = "cbToggleUsers";

	internal const string m_csHiddenDeleteConfirmed = "__ParamDelC__";

	internal const string m_csHiddenDeleteProfileRef = "__ParamDelP__";

	internal const string m_csHiddenManagePersonalSiteRef = "__ParamMngPS__";

	internal const string m_csHiddenAddPersonalSiteOwnersRef = "__ParamAddPSOwners__";

	private const string strSubtypesList = "subtypesList";

	private const string strParameterGuid = "guid";

	private const string strImageCheckAll = "checkall.gif";

	private const string strImageCheckNone = "unchecka.gif";

	private const string strImageNew = "newitem.gif";

	private const string strImageDelete = "delitem.gif";

	private const string strImageEdit = "edititem.gif";

	private const string strImageECB = "editicon.gif";

	internal const string strRestartNumberingAndSubmit = "RestartNumberingAndSubmit";

	private const string m_csRestartPagingEvent = "Go";

	private const string strViewChooserActive = "Active";

	private const string strViewChooserMarkDeleted = "MarkDeleted";

	private ProfileType m_propProfileType;

	private ProfileSubtype m_subtypeSelection;

	private ICollection m_SubtypeCollection;

	private TextBoxLoc txtStartsWith;

	private int m_nTotalMatches;

	internal HtmlMenu mnu;

	internal bool m_bShowActive = true;

	public int TotalMatches => m_nTotalMatches;

	internal bool bShowActive
	{
		get
		{
			return m_bShowActive;
		}
		set
		{
			m_bShowActive = value;
		}
	}

	internal TextBoxLoc StartsWith
	{
		get
		{
			if (txtStartsWith == null)
			{
				txtStartsWith = (TextBoxLoc)Page.FindControl("txtSearch");
			}
			return txtStartsWith;
		}
		set
		{
			txtStartsWith = value;
		}
	}

	public ProfileQueryUsers()
	{
		m_propProfileType = ProfileType.User;
		string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ProfileType");
		if (value == "Organization")
		{
			m_propProfileType = ProfileType.Organization;
		}
		_FillSubtypeCollection();
		base.HasOwnQueryContext = true;
		base.SupportSortBy = false;
		base.SupportActionsMenu = true;
		base.SupportItemIcon = false;
		base.IncludeManagementControls = true;
		if (m_propProfileType == ProfileType.Organization)
		{
			base.ColumnDisplayNames = StringResourceManager.GetString(LocStringId.ProfileAdmin_MgrDSServer_DN_Column_Text) + "; ";
			base.ColumnURIs = "PreferredName";
			base.ColumnWidths = "100%";
			base.ColumnNumberForEachItem = 1;
		}
		else
		{
			base.ColumnDisplayNames = StringResourceManager.GetString(LocStringId.UserProfileManage_AccountName_Text) + "; " + StringResourceManager.GetString(LocStringId.UserProfileManage_PreferredName_Text) + "; " + StringResourceManager.GetString(LocStringId.UserProfileManage_Email_Text) + "; ";
			base.ColumnURIs = "NTName, PreferredName, Email";
			base.ColumnWidths = "33%, 33%, 33%";
			base.ColumnNumberForEachItem = 3;
		}
		base.FixLayout = false;
		RowNumberForEachItem = 1;
		base.OpenNewWindowForMatchingItems = false;
		base.AdvancedPagingControlMode = 3;
		ChromeType = PartChromeType.None;
		base.ResultListID = "ViewProfiles";
		IsAdminContextOnly = true;
		ImageColumnStyleOverride = "style=\"padding-top:0px;padding-bottom:0px\"";
		m_bSupportTrimMatchingItemsToStart = true;
		base.SupportItemIcon = true;
		base.IsItemIconClickable = false;
		IconColumnWidth = "47px";
		base.SpacingStyleSheetID = 42;
		base.LocIdForNoResults = LocStringId.UserProfileManage_NoResults_Text;
		base.UseAlternatingColors = true;
		if (m_SubtypeCollection == null)
		{
			return;
		}
		string value2 = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ProfileSubtypeType");
		foreach (ProfileSubtype item in m_SubtypeCollection)
		{
			if (string.IsNullOrEmpty(value2) || item.Name.Equals(value2))
			{
				m_subtypeSelection = item;
				break;
			}
		}
	}

	internal override void PreRenderManagementControl()
	{
		if (!(ProfileAdminPage.CurrentApplicationProxy == null))
		{
			string valueToEncode = "User";
			if (m_propProfileType == ProfileType.Organization)
			{
				valueToEncode = "Organization";
			}
			string text = SPHttpUtility.UrlKeyValueEncode("ProfileType", valueToEncode);
			if (!ProfileAdminPage.IsTenantAdmin)
			{
				string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ApplicationID");
				text = text + "&" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", value);
			}
			ToolBarButton toolBarButton = new ToolBarButton();
			ToolBarButton toolBarButton2 = new ToolBarButton();
			toolBarButton.ID = "btnNew";
			toolBarButton.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "newitem.gif");
			toolBarButton.AllowScriptInUrl = true;
			toolBarButton.NavigateUrl = "javascript:NewProfile();";
			if (m_propProfileType == ProfileType.Organization)
			{
				toolBarButton.NavigateUrl = "javascript:NewOrgProfile();";
			}
			toolBarButton.Text = StringResourceManager.GetString(LocStringId.UserProfileManage_New_Caption);
			toolBarButton.AccessKey = StringResourceManager.GetString(LocStringId.UserProfileManage_New_AccessKey);
			toolBarButton2.ID = "btnDelete";
			toolBarButton2.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "delitem.gif");
			toolBarButton2.AllowScriptInUrl = true;
			toolBarButton2.NavigateUrl = "javascript:DeleteProfileMultiple()";
			toolBarButton2.Text = StringResourceManager.GetString(LocStringId.UserProfileManage_Delete_Caption);
			toolBarButton2.AccessKey = StringResourceManager.GetString(LocStringId.UserProfileManage_Delete_AccessKey);
			string text2 = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ConsoleView");
			if (string.IsNullOrEmpty(text2))
			{
				text2 = "Active";
			}
			ToolBarDropDownList toolBarDropDownList = new ToolBarDropDownList();
			toolBarDropDownList.ID = "ddlView";
			toolBarDropDownList.Text = StringResourceManager.GetString(LocStringId.ViewAudienceViews);
			toolBarDropDownList.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.UserProfileManage_ViewChooser_AciveProfile_Text), "Active"));
			toolBarDropDownList.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.UserProfileManage_ViewChooser_MarkDelProfileNoComma_Text), "MarkDeleted"));
			string value2 = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ProfileSubtypeType");
			string text3 = ((value2 != null) ? ("&" + SPHttpUtility.UrlKeyValueEncode("ProfileSubtypeType") + "=" + SPHttpUtility.UrlKeyValueEncode(value2)) : "");
			toolBarDropDownList.ClientOnChangeScript = "javascript:MSOWebPartPage_SetWindowLocation('ProfMngr.aspx?" + text + text3 + "&ConsoleView=' + this.value);return false;";
			ToolBarButton toolBarButton3 = new ToolBarButton();
			toolBarButton3.Text = StringResourceManager.GetString(LocStringId.ProfileAdmin_MgrProfileProperty_ManageSubtypes_Caption);
			toolBarButton3.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "modifyview.gif");
			toolBarButton3.NavigateUrl = "ManageSubtypes.aspx?" + text;
			toolBarButton3.AccessKey = StringResourceManager.GetString(LocStringId.ProfileAdmin_MgrProperty_ManageSubTypes_AccessKey);
			ToolBarDropDownList toolBarDropDownList2 = new ToolBarDropDownList();
			toolBarDropDownList2.ID = "subtypesList";
			toolBarDropDownList2.Text = StringResourceManager.GetString(LocStringId.UserProfileManage_SelectSubType_Text);
			_FillSubtypesDropDownList(toolBarDropDownList2);
			string text4 = ((text2 != null) ? ("&" + SPHttpUtility.UrlKeyValueEncode("ConsoleView") + "=" + SPHttpUtility.UrlKeyValueEncode(text2)) : "");
			toolBarDropDownList2.ClientOnChangeScript = "javascript:window.location.href='ProfMngr.aspx?" + text + text4 + "&" + SPHttpUtility.UrlKeyValueEncode("ProfileSubtypeType") + "=' + encodeURIComponent(this.value);return false;";
			toolBarDropDownList.SelectedValue = text2;
			m_ctrlManagementToolBar.Controls.Add(toolBarButton);
			m_ctrlManagementToolBar.Controls.Add(new ToolBarSeparator());
			m_ctrlManagementToolBar.Controls.Add(toolBarButton2);
			m_ctrlManagementToolBar.Controls.Add(new ToolBarSeparator());
			if (m_propProfileType == ProfileType.User)
			{
				m_ctrlManagementToolBar.Controls.Add(toolBarDropDownList);
				m_ctrlManagementToolBar.Controls.Add(new ToolBarSeparator());
			}
			m_ctrlManagementToolBar.Controls.Add(toolBarButton3);
			m_ctrlManagementToolBar.Controls.Add(new ToolBarSeparator());
			m_ctrlManagementToolBar.Controls.Add(toolBarDropDownList2);
		}
	}

	protected override void CreateActionMenusTemplates()
	{
		if (base.SupportActionsMenu && !(ProfileAdminPage.CurrentApplicationProxy == null))
		{
			mnu = new HtmlMenu();
			Controls.Add(mnu);
			mnu.ID = "EditECB";
			mnu.AccessKey = StringResourceManager.GetString(LocStringId.UserProfileManage_ECBMenu_AccessKey);
			HtmlMenuItem htmlMenuItem = new HtmlMenuItem();
			htmlMenuItem.ImageURL = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "edititem.gif");
			htmlMenuItem.ID = "Edit";
			if (m_propProfileType == ProfileType.User)
			{
				htmlMenuItem.ScriptFunc = "EditProfile";
				htmlMenuItem.Text = StringResourceManager.GetString(LocStringId.UserProfileManage_EditProfile_Text);
			}
			else
			{
				htmlMenuItem.ScriptFunc = "EditOrgProfile";
				htmlMenuItem.Text = StringResourceManager.GetString(LocStringId.OrgProfileManage_EditProfile_Text);
			}
			htmlMenuItem.Parameters = "guid";
			HtmlMenuItem htmlMenuItem2 = new HtmlMenuItem();
			htmlMenuItem2.ImageURL = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "delitem.gif");
			htmlMenuItem2.ID = "Delete";
			htmlMenuItem2.ScriptFunc = "DeleteProfile";
			htmlMenuItem2.Parameters = "guid";
			htmlMenuItem2.Text = StringResourceManager.GetString(LocStringId.UserProfileManage_DeleteProfile_Text);
			mnu.MenuItems.Add(htmlMenuItem);
			mnu.MenuItems.Add(htmlMenuItem2);
			if (m_propProfileType == ProfileType.User && !PeopleSetup.OnlyBasicFeaturesInstalled())
			{
				HtmlMenuItem htmlMenuItem3 = new HtmlMenuItem();
				htmlMenuItem3.ID = "ManagePersonalSite";
				htmlMenuItem3.ScriptFunc = "ManagePersonalSite";
				htmlMenuItem3.Parameters = "guid";
				htmlMenuItem3.Text = StringResourceManager.GetString(LocStringId.UserProfileManage_ManagePersonalSite_Text);
				mnu.MenuItems.Add(htmlMenuItem3);
				HtmlMenuItem htmlMenuItem4 = new HtmlMenuItem();
				htmlMenuItem4.ID = "AddPersonalSiteOwners";
				htmlMenuItem4.ScriptFunc = "AddPersonalSiteOwners";
				htmlMenuItem4.Parameters = "guid";
				htmlMenuItem4.Text = StringResourceManager.GetString(LocStringId.SvrAdminDefault_Mannage_SiteOwners);
				mnu.MenuItems.Add(htmlMenuItem4);
			}
		}
	}

	protected override string GenerateMenuButtonHtmlForItem(DataRow oneDataRow, int iRow, string strHtmlInECB)
	{
		string empty = string.Empty;
		empty = ((m_propProfileType != ProfileType.Organization) ? oneDataRow["UserID"].ToString() : oneDataRow["OrgID"].ToString());
		HtmlMenuButton htmlMenuButton = new HtmlMenuButton();
		htmlMenuButton.ID = PrefixPartSpecificID(empty);
		htmlMenuButton.ItemID = empty;
		htmlMenuButton.UseWSSMenu = true;
		htmlMenuButton.DisplayHtml = strHtmlInECB;
		htmlMenuButton.MenuID = mnu.ClientID;
		htmlMenuButton.Parameters.Add("guid", empty);
		return htmlMenuButton.RenderAsHtml();
	}

	internal override string GenerateHtmlResultHeaderForItemIcon()
	{
		if (m_nTotalMatches > 0)
		{
			string text = SPHttpUtility.HtmlUrlAttributeEncode(HttpEncodingUtility.UrlPathEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "unchecka.gif")));
			return "<a href=\"javascript:Toggle();\" title=\"" + HttpEncodingUtility.HtmlAttributeEncode(StringResourceManager.GetString(LocStringId.UserProfileManage_CheckboxAll_AltText)) + "\"><img name=\"" + HttpEncodingUtility.HtmlAttributeEncode("cbToggleUsers") + "\" border=0 id=\"" + HttpEncodingUtility.HtmlAttributeEncode("cbToggleUsers") + "\"  alt=\"" + HttpEncodingUtility.HtmlAttributeEncode(StringResourceManager.GetString(LocStringId.UserProfileManage_CheckboxAll_AltText)) + "\"  src=\"" + text + "\"></a>";
		}
		return string.Empty;
	}

	protected override string GenerateHtmlForItemIcon(DataRow oneDataRow, int iIndexOfItemInDataSet, int iIndexOfItemInGroup, string strElemIDPrefix)
	{
		string empty = string.Empty;
		string attributeToEncode = string.Empty;
		if (m_propProfileType == ProfileType.Organization)
		{
			empty = (string)oneDataRow["PreferredName"];
			if (oneDataRow["OrgID"] != DBNull.Value && oneDataRow["OrgID"] != null)
			{
				attributeToEncode = oneDataRow["OrgID"].ToString();
			}
		}
		else
		{
			empty = ((oneDataRow["PreferredName"] == DBNull.Value || oneDataRow["PreferredName"] == null) ? ((string)oneDataRow["NTName"]) : ((string)oneDataRow["PreferredName"]));
			if (oneDataRow["UserID"] != DBNull.Value && oneDataRow["UserID"] != null)
			{
				attributeToEncode = oneDataRow["UserID"].ToString();
			}
		}
		return "<input type=checkbox name=\"" + HttpEncodingUtility.HtmlAttributeEncode("cbCheckedUsers") + "\" value=\"" + HttpEncodingUtility.HtmlAttributeEncode(attributeToEncode) + "," + HttpEncodingUtility.HtmlAttributeEncode(empty) + "\" title=\"" + HttpEncodingUtility.HtmlAttributeEncode(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.UserProfileManage_CheckboxOne_AltText), new object[1] { empty })) + "\" onclick=\"ClearToggle();\" id=\"" + HttpEncodingUtility.HtmlAttributeEncode("cbCheckedUsers") + "\">";
	}

	protected override int GetTotalMatchingItemNum()
	{
		return m_nTotalMatches;
	}

	protected override object IssueQuery(string strQuery, int startRowIndex, int endRowIndex)
	{
		StopProcessingRequestIfNotNeeded();
		DataSet dataSet = new DataSet();
		if (ProfileAdminPage.CurrentApplicationProxy == null || StartsWith == null)
		{
			return dataSet;
		}
		if (string.IsNullOrEmpty(StartsWith.Text))
		{
			HttpRequest request = HttpContext.Current.Request;
			if (!Page.IsPostBack && SPRequestParameterUtility.GetValue<string>(request, "q") != null)
			{
				SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "__SetAction__", strJS_SetFormAction());
				StartsWith.Text = SPRequestParameterUtility.GetValue<string>(request, "q");
			}
		}
		int nSubtypeId = -1;
		if (m_subtypeSelection != null)
		{
			nSubtypeId = m_subtypeSelection.SubtypeID;
		}
		ProfileSearchFlags sFlags = ((m_propProfileType == ProfileType.User) ? ProfileSearchFlags.User : ProfileSearchFlags.Organization);
		string[] searchPatterns = StartsWith.Text.Split(' ');
		UserProfileApplicationProxy currentApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
		bool? bDeleted = null;
		string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ConsoleView");
		if (!string.IsNullOrEmpty(value))
		{
			bDeleted = value.Equals("MarkDeleted");
		}
		ProfileBase[] array = ProfileSearchManager.GetProfileSearchManager(currentApplicationProxy, ProfileAdminPage.CurrentPartitionId).Search(searchPatterns, sFlags, nSubtypeId, bDeleted);
		DataTable dataTable = new DataTable();
		dataTable.Columns.Add("NTName", typeof(string));
		dataTable.Columns.Add("PreferredName", typeof(string));
		dataTable.Columns.Add("Email", typeof(string));
		dataTable.Columns.Add("UserID", typeof(Guid));
		dataTable.Columns.Add("OrgID", typeof(Guid));
		if (array != null)
		{
			int num = 0;
			ProfileBase[] array2 = array;
			foreach (ProfileBase profileBase in array2)
			{
				num = checked(num + 1);
				if (num <= startRowIndex || num >= endRowIndex)
				{
					continue;
				}
				DataRow dataRow = dataTable.NewRow();
				if (m_propProfileType == ProfileType.User)
				{
					UserProfile userProfile = profileBase as UserProfile;
					dataRow["UserID"] = userProfile.ID;
					if (userProfile["AccountName"] != null)
					{
						dataRow["NTName"] = userProfile["AccountName"].Value;
					}
					if (userProfile["PreferredName"] != null)
					{
						dataRow["PreferredName"] = userProfile["PreferredName"].Value;
					}
					if (userProfile["WorkEmail"] != null)
					{
						dataRow["Email"] = userProfile["WorkEmail"].Value;
					}
				}
				else
				{
					OrganizationProfile organizationProfile = profileBase as OrganizationProfile;
					dataRow["OrgID"] = organizationProfile.ID;
					if (organizationProfile["PreferredName"] != null)
					{
						dataRow["PreferredName"] = organizationProfile["PreferredName"].Value;
					}
				}
				dataTable.Rows.Add(dataRow);
			}
		}
		dataSet.Tables.Add(dataTable);
		m_nTotalMatches = dataTable.Rows.Count;
		return dataSet;
	}

	private string strJS_RestartNumberingAndSubmit()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		stringBuilder.Append("\r\n\t\t\t\t\tfunction RestartNumberingAndSubmit()\r\n\t\t\t\t\t{\r\n\t\t\t\t\t\tClearActions();\r\n\t\t\t\t\t\tdocument.forms[0]." + m_strWhoFiredEventHiddenCtrlName + ".value = 'Go';\r\n\t\t\t\t\t\tdocument.forms[0].submit();\r\n\t\t\t\t\t}\r\n\t\t\t");
		return stringBuilder.ToString();
	}

	protected override void OnPreRender(object sender, EventArgs e)
	{
		if (!(ProfileAdminPage.CurrentApplicationProxy == null) && StartsWith != null)
		{
			SPPageContentManager.RegisterHiddenField(Page, "__ParamMngPS__", "");
			SPPageContentManager.RegisterHiddenField(Page, "__ParamDelP__", "");
			SPPageContentManager.RegisterHiddenField(Page, "__ParamDelC__", "");
			SPPageContentManager.RegisterHiddenField(Page, "__ParamAddPSOwners__", "");
			SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "__ProfileScript__", strScriptGen());
			SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "__RestartNumberingAndSubmit__", strJS_RestartNumberingAndSubmit());
			base.OnPreRender(sender, e);
			SPPageContentManager.RegisterStartupScript(Page, GetType(), "__SetProfileFocus__", strJS_SetFocus());
		}
	}

	public override void CreateCustomMenu()
	{
		string text = "EditProfile";
		string text2 = null;
		string text3 = null;
		if (m_propProfileType == ProfileType.Organization)
		{
			text = "EditOrgProfile";
			text2 = StringResourceManager.GetString(LocStringId.OrgProfileManage_EditProfile_Text);
			text3 = string.Empty;
		}
		else
		{
			text2 = SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.UserProfileManage_EditProfile_Text));
			text3 = "\r\n  CAMOpt(menu, '" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.UserProfileManage_ManagePersonalSite_Text)) + "', 'ManagePersonalSite();');";
			text3 = text3 + " CAMOpt(menu, '" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.SvrAdminDefault_Mannage_SiteOwners)) + "', 'AddPersonalSiteOwners();');";
		}
		base.CreateCustomMenu();
		SPPageContentManager.RegisterStartupScript(Page, GetType(), "__CustomMenu__", "\r\nfunction Custom_AddListMenuItems(menu, ctx)\r\n{\r\n  CAMOpt(menu, '" + text2 + "', '" + text + "();', '" + SPHttpUtility.EcmaScriptStringLiteralEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "edititem.gif")) + "');\r\n  CAMOpt(menu, '" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.UserProfileManage_DeleteProfile_Text)) + "', 'DeleteProfile();', '" + SPHttpUtility.EcmaScriptStringLiteralEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "delitem.gif")) + "');" + text3 + "\r\n\r\n  return true;\r\n}\r\n");
	}

	private void _FillSubtypesDropDownList(ToolBarDropDownList drpSubtypesSelector)
	{
		drpSubtypesSelector.Items.Clear();
		if (m_SubtypeCollection == null)
		{
			_FillSubtypeCollection();
		}
		if (m_SubtypeCollection == null)
		{
			return;
		}
		foreach (ProfileSubtype item in m_SubtypeCollection)
		{
			drpSubtypesSelector.Items.Add(new ListItem(item.DisplayName, item.Name));
			if (m_subtypeSelection == null)
			{
				m_subtypeSelection = item;
			}
		}
		if (m_subtypeSelection != null)
		{
			drpSubtypesSelector.SelectedValue = m_subtypeSelection.Name;
		}
	}

	private void _FillSubtypeCollection()
	{
		if (!(ProfileAdminPage.CurrentApplicationProxy == null))
		{
			UserProfileApplicationProxy currentApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
			ProfileSubtypeManager profileSubtypeManager = ProfileSubtypeManager.Get(currentApplicationProxy, ProfileAdminPage.CurrentPartitionId);
			if (profileSubtypeManager != null)
			{
				m_SubtypeCollection = profileSubtypeManager.GetSubtypesForProfileType(m_propProfileType);
			}
		}
	}

	private string strJS_SetFormAction()
	{
		return "\ndocument.forms[0].action = 'ProfMngr.aspx';\n";
	}

	private string strJS_SetFocus()
	{
		string text = SPRequestParameterUtility.TryGetValueCheckType<Guid>(HttpContext.Current.Request, "guid");
		if (text == null)
		{
			return string.Empty;
		}
		string empty = string.Empty;
		empty = ((!string.IsNullOrEmpty(text)) ? PrefixPartSpecificID(text) : (ID + ":btnNew"));
		return "\nobj=document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(empty) + "');\nif (obj!=null) obj.focus();";
	}

	private string strScriptGen()
	{
		string scriptLiteralToEncode = SPHttpUtility.HtmlUrlAttributeEncode(HttpEncodingUtility.UrlPathEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "checkall.gif")));
		string scriptLiteralToEncode2 = SPHttpUtility.HtmlUrlAttributeEncode(HttpEncodingUtility.UrlPathEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "unchecka.gif")));
		string scriptLiteralToEncode3 = string.Empty;
		if (SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ConsoleView") != null)
		{
			scriptLiteralToEncode3 = "&" + SPHttpUtility.UrlKeyValueEncode("ConsoleView", SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ConsoleView"));
		}
		string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ApplicationID");
		string valueToEncode = "User";
		if (m_propProfileType == ProfileType.Organization)
		{
			valueToEncode = "Organization";
		}
		string text = "&" + SPHttpUtility.UrlKeyValueEncode("ProfileType", valueToEncode);
		if (!string.IsNullOrEmpty(value))
		{
			text = text + "&" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", value);
		}
		string value2 = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ProfileSubtypeType");
		if (!string.IsNullOrEmpty(value2))
		{
			text = text + "&" + SPHttpUtility.UrlKeyValueEncode("ProfileSubtypeType", value2);
		}
		StringBuilder stringBuilder = new StringBuilder(1024);
		stringBuilder.Append("\r\n\t\t\t\t\tfunction ClearToggle()\r\n\t\t\t\t\t{\r\n\t\t\t\t\t\tcbToggle = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode("cbToggleUsers") + "');\r\n\t\t\t\t\t\tcbToggle.src = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode2) + "';\r\n\t\t\t\t\t}\r\n\r\n\t\t\t\t\tfunction Toggle()\r\n\t\t\t\t\t{\r\n\t\t\t\t\t\tcbToggle = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode("cbToggleUsers") + "');\r\n\t\t\t\t\t\tif (cbToggle.src.indexOf('" + SPHttpUtility.EcmaScriptStringLiteralEncode("unchecka.gif") + "') >= 0) {\r\n\t\t\t\t\t\t\tcbToggle.src = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "';\r\n\t\t\t\t\t\t\tSetAll(true);\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t\telse {\r\n\t\t\t\t\t\t\tcbToggle.src = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode2) + "';\r\n\t\t\t\t\t\t\tSetAll(false);\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t}\r\n\t\t\t\t\t\r\n\t\t\t\t\tfunction SetAll(bToggle)\r\n\t\t\t\t\t{\r\n\t\t\t\t\t\tcbAll = document.forms[0]." + SPHttpUtility.NoEncode("cbCheckedUsers") + ";\r\n\t\t\t\t\t\tif (!cbAll)\r\n\t\t\t\t\t\t\treturn;\r\n\r\n\t\t\t\t\t\tif (!cbAll.length) {\r\n\t\t\t\t\t\t\tcbAll.checked = bToggle;\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t\telse {\r\n\t\t\t\t\t\t\tfor (i = 0; i < cbAll.length; i++) {\r\n\t\t\t\t\t\t\t\tcbAll[i].checked = bToggle;\r\n\t\t\t\t\t\t\t}\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t}\r\n\r\n\t\t\t\t\tfunction ClearActions()\r\n\t\t\t\t\t{\r\n\t\t\t\t\t\tdocument.forms[0]." + SPHttpUtility.NoEncode("__ParamDelC__") + ".value = \"\";\r\n\t\t\t\t\t\tdocument.forms[0]." + SPHttpUtility.NoEncode("__ParamDelP__") + ".value = \"\";\r\n\t\t\t\t\t\tdocument.forms[0]." + SPHttpUtility.NoEncode("__ParamMngPS__") + ".value = \"\";\r\n\t\t\t\t\t\tdocument.forms[0]." + SPHttpUtility.NoEncode("__ParamAddPSOwners__") + ".value = \"\";\r\n\t\t\t\t\t}\r\n\r\n\t\t\t\t\tfunction DeleteProfileMultiple()\r\n\t\t\t\t\t{\r\n\t\t\t\t\t\tClearActions();\r\n\t\t\t\t\t\tcbAll = document.forms[0]." + SPHttpUtility.NoEncode("cbCheckedUsers") + ";\r\n\t\t\t\t\t\tif (cbAll == null) {\r\n\t\t\t\t\t\t\treturn;\r\n\t\t\t\t\t\t}\r\n\r\n\t\t\t\t\t\tvar count = 0;\r\n\t\t\t\t\t\tvar acct = \"\";\r\n\t\t\t\t\t\tvar guid = \"\";\r\n\t\t\t\t\t\tvar max = 0;\r\n\r\n\t\t\t\t\t\tif (!cbAll.length) {\r\n\t\t\t\t\t\t\tchkbox = cbAll;\r\n\t\t\t\t\t\t\tif ((chkbox != null) && (chkbox.checked)) {\r\n\t\t\t\t\t\t\t\tacct = chkbox.value.substring(chkbox.value.indexOf(\",\") + 1, chkbox.value.length);\r\n\t\t\t\t\t\t\t\tguid = chkbox.value.substring(0, chkbox.value.indexOf(\",\"));\r\n\t\t\t\t\t\t\t\tcount++;\r\n\t\t\t\t\t\t\t}\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t\telse \r\n\t\t\t\t\t\t{\r\n\t\t\t\t\t\t\tmax = cbAll.length;\r\n\t\t\t\t\t\t\tfor (var idx = 0; idx < max; idx++) {\r\n\t\t\t\t\t\t\t\tchkbox = cbAll[idx];\r\n\t\t\t\t\t\t\t\tif ((chkbox != null) && (chkbox.checked)) {\r\n\t\t\t\t\t\t\t\t\tacct = chkbox.value.substring(chkbox.value.indexOf(\",\") + 1, chkbox.value.length);\r\n\t\t\t\t\t\t\t\t\tguid = chkbox.value.substring(0, chkbox.value.indexOf(\",\"));\r\n\t\t\t\t\t\t\t\t\tcount++;\r\n\t\t\t\t\t\t\t\t}\r\n\t\t\t\t\t\t\t}\r\n\t\t\t\t\t\t}\r\n\r\n\t\t\t\t\t\tstrMessageMultiple = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.UserProfileManage_ConfirmDeleteMultiple_Text)) + "\";\r\n\t\t\t\t\t\t\r\n\t\t\t\t\t\tif (count == 0) \r\n\t\t\t\t\t\t{\r\n\t\t\t\t\t\t\treturn;\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t\telse if (count == 1)\r\n\t\t\t\t\t\t{\r\n\t\t\t\t\t\t\tstrMessage = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.UserProfileManage_ConfirmDelete_Text)) + "\";\r\n\t\t\t\t\t\t\tif (confirm(strMessage.replace('{0}', acct)))\r\n\t\t\t\t\t\t\t{\r\n\t\t\t\t\t\t\t\tdocument.forms[0]." + SPHttpUtility.NoEncode("__ParamDelP__") + ".value = guid;\r\n\t\t\t\t\t\t\t\tdocument.forms[0].submit();\r\n\t\t\t\t\t\t\t}\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t\telse if (confirm(strMessageMultiple.replace('{0}', count)))\r\n\t\t\t\t\t\t{\t\t\t\t\r\n\t\t\t\t\t\t\tfor (var idx = 0; idx < max; idx++) {\r\n\t\t\t\t\t\t\t\tvar cb = cbAll[idx];\r\n\t\t\t\t\t\t\t\tcb.value = cb.value.substring(0, cb.value.indexOf(\",\"));\r\n\t\t\t\t\t\t\t}\t\t\t\r\n\t\t\t\t\t\t\tdocument.forms[0]." + SPHttpUtility.NoEncode("__ParamDelC__") + ".value = \"1\";\r\n\t\t\t\t\t\t\tdocument.forms[0].submit();\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t}\t\r\n\t\t\t\t\tfunction NewProfile()\r\n\t\t\t\t\t{\r\n\t\t\t\t\t\ttry {\r\n\t\t\t\t\t\t\tdocument.location.href = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(HttpEncodingUtility.UrlPathEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWebAndTenantCheck, "ProfNew.aspx"))) + "?q=\" + encodeURIComponent(document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(StartsWith.ClientID) + "').value) + \"" + text + "\";\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t\tcatch (e) {\r\n\t\t\t\t\t\t\tdocument.location.href = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(HttpEncodingUtility.UrlPathEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWebAndTenantCheck, "ProfNew.aspx"))) + "?q=\" + escape(document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(StartsWith.ClientID) + "').value) + \"" + text + "\";\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t}\t\r\n\t\t\t\t\tfunction EditProfile()\r\n\t\t\t\t\t{\r\n\t\t\t\t\t\ttry {\r\n\t\t\t\t\t\t\tdocument.location.href = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(HttpEncodingUtility.UrlPathEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWebAndTenantCheck, "ProfAdminEdit.aspx"))) + "?guid=\" + currentItemID + \"&q=\" + encodeURIComponent(document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(StartsWith.ClientID) + "').value) + \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode3) + text + "\";\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t\tcatch (e) {\r\n\t\t\t\t\t\t\tdocument.location.href = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(HttpEncodingUtility.UrlPathEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWebAndTenantCheck, "ProfAdminEdit.aspx"))) + "?guid=\" + currentItemID + \"&q=\" + escape(document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(StartsWith.ClientID) + "').value) + \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode3) + text + "\";\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t}\t\r\n\t\t\t\t\tfunction NewOrgProfile()\r\n\t\t\t\t\t{\r\n\t\t\t\t\t\ttry {\r\n\t\t\t\t\t\t\tdocument.location.href = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(HttpEncodingUtility.UrlPathEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWebAndTenantCheck, "OrgNew.aspx"))) + "?q=\" + encodeURIComponent(document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(StartsWith.ClientID) + "').value) + \"" + text + "\";\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t\tcatch (e) {\r\n\t\t\t\t\t\t\tdocument.location.href = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(HttpEncodingUtility.UrlPathEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWebAndTenantCheck, "OrgNew.aspx"))) + "?q=\" + escape(document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(StartsWith.ClientID) + "').value) + \"" + text + "\";\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t}\t\r\n\t\t\t\t\tfunction EditOrgProfile()\r\n\t\t\t\t\t{\r\n\t\t\t\t\t\ttry {\r\n\t\t\t\t\t\t\tdocument.location.href = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(HttpEncodingUtility.UrlPathEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWebAndTenantCheck, "OrgAdminEdit.aspx"))) + "?guid=\" + currentItemID + \"&q=\" + encodeURIComponent(document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(StartsWith.ClientID) + "').value) + \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode3) + text + "\";\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t\tcatch (e) {\r\n\t\t\t\t\t\t\tdocument.location.href = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(HttpEncodingUtility.UrlPathEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWebAndTenantCheck, "OrgAdminEdit.aspx"))) + "?guid=\" + currentItemID + \"&q=\" + escape(document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(StartsWith.ClientID) + "').value) + \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode3) + text + "\";\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t}\t\r\n\t\t\t\t\tfunction ManagePersonalSite()\r\n\t\t\t\t\t{\r\n\t\t\t\t\t\tClearActions();\r\n\t\t\t\t\t\tdocument.forms[0]." + SPHttpUtility.NoEncode("__ParamMngPS__") + ".value = currentItemID;\r\n\t\t\t\t\t\tdocument.forms[0].submit();\r\n\t\t\t\t\t}\r\n\t\t\t\t\tfunction AddPersonalSiteOwners()\r\n\t\t\t\t\t{\r\n\t\t\t\t\t\tClearActions();\r\n\t\t\t\t\t\tdocument.forms[0]." + SPHttpUtility.NoEncode("__ParamAddPSOwners__") + ".value = currentItemID;\r\n\t\t\t\t\t\tdocument.forms[0].submit();\r\n\t\t\t\t\t}\r\n\t\t\t\t\tfunction DeleteProfile()\r\n\t\t\t\t\t{\r\n\t\t\t\t\t\tClearActions();\r\n\t\t\t\t\t\tvar acct = GetUserName(currentItemID);\r\n\t\t\t\t\t\tstrMessage = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.UserProfileManage_ConfirmDelete_Text)) + "\";\r\n\t\t\t\t\t\tif (confirm(strMessage.replace('{0}', acct)))\r\n\t\t\t\t\t\t{\t\t\t\t\t\t\t\r\n\t\t\t\t\t\t\tdocument.forms[0]." + SPHttpUtility.NoEncode("__ParamDelP__") + ".value = currentItemID;\r\n\t\t\t\t\t\t\tdocument.forms[0].submit();\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t}\t\t\r\n\t\t\t\t\tfunction GetUserName(Profile) \r\n\t\t\t\t\t{\r\n\t\t\t\t\t\tcbAll = document.forms[0]." + SPHttpUtility.NoEncode("cbCheckedUsers") + ";\r\n\t\t\t\t\t\tif (cbAll == null) {\r\n\t\t\t\t\t\t\treturn '';\r\n\t\t\t\t\t\t}\r\n\r\n\t\t\t\t\t\tif (!cbAll.length) {\r\n\t\t\t\t\t\t\tacct = cbAll.value.substring(cbAll.value.indexOf(\",\") + 1, cbAll.value.length);\r\n\t\t\t\t\t\t\tguid = cbAll.value.substring(0, cbAll.value.indexOf(\",\"));\r\n\t\t\t\t\t\t\tif (guid == Profile) {\r\n\t\t\t\t\t\t\t\treturn acct;\r\n\t\t\t\t\t\t\t}\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t\telse \r\n\t\t\t\t\t\t{\r\n\t\t\t\t\t\t\tfor (var idx = 0; idx < cbAll.length; idx++) {\r\n\t\t\t\t\t\t\t\tchkbox = cbAll[idx];\r\n\t\t\t\t\t\t\t\tif (chkbox != null) {\r\n\t\t\t\t\t\t\t\t\tacct = chkbox.value.substring(chkbox.value.indexOf(\",\") + 1, chkbox.value.length);\r\n\t\t\t\t\t\t\t\t\tguid = chkbox.value.substring(0, chkbox.value.indexOf(\",\"));\r\n\t\t\t\t\t\t\t\t\tif (guid == Profile) {\r\n\t\t\t\t\t\t\t\t\t\treturn acct;\r\n\t\t\t\t\t\t\t\t\t}\r\n\t\t\t\t\t\t\t\t}\r\n\t\t\t\t\t\t\t}\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t\treturn '';\r\n\t\t\t\t\t}\r\n\t\t\t");
		return stringBuilder.ToString();
	}
}
