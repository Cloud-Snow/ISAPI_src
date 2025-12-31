using System;
using System.Data;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Portal.UserProfiles.AdminUI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ManagePrivacyPolicyControl : QueryResultBase
{
	private const string m_cstrIdColumn = "Id";

	private const string m_cstrNameColumn = "DisplayName";

	private const string m_cstrGroupColumn = "GroupName";

	private const string m_cstrPolicyColumn = "PolicyString";

	private const string m_cstrDefaultPrivacyColumn = "DefaultItemSecurityString";

	private const string m_cstrOverridableColumn = "IsItemSecurityOverridableString";

	private HtmlMenu m_MenuNormal;

	private HtmlMenu m_MenuProfile;

	private string m_strApplicationId;

	public ManagePrivacyPolicyControl()
	{
		base.Init += RegisterFocusScript;
	}

	protected override object IssueQuery(string strQuery, int startRowIndex, int endRowIndex)
	{
		PrivacyPolicyManager instanceForProxy = PrivacyPolicyManager.GetInstanceForProxy(ProfileAdminPage.CurrentApplicationProxy, ProfileAdminPage.CurrentPartitionId);
		return instanceForProxy.GetDataSet();
	}

	protected override void OnInit(object sender, EventArgs e)
	{
		m_strApplicationId = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ApplicationID");
		base.SpacingStyleSheetID = 42;
		base.UseAlternatingColors = true;
		base.HasOwnQueryContext = true;
		base.SupportGroupBy = true;
		base.TopPadding = 6;
		base.SupportSortBy = false;
		base.SupportActionsMenu = true;
		base.SupportItemIcon = false;
		base.IncludeManagementControls = false;
		base.OpenNewWindowForMatchingItems = false;
		ChromeType = PartChromeType.None;
		base.ResultListID = "SPS_MNGPRIV";
		base.LocIdForNoResults = LocStringId.UserProfileManage_NoResults_Text;
		IsAdminContextOnly = true;
		base.ColumnDisplayNames = StringResourceManager.GetString(LocStringId.PrivacyPolicy_Name_ColumnText) + "; " + StringResourceManager.GetString(LocStringId.PrivacyPolicy_Policy_ColumnText) + "; " + StringResourceManager.GetString(LocStringId.PrivacyPolicy_DefaultPrivacy_ColumnText) + "; " + StringResourceManager.GetString(LocStringId.PrivacyPolicy_Overridable_ColumnText) + "; ";
		base.ColumnURIs = "DisplayName,";
		base.ColumnURIs += "PolicyString,";
		base.ColumnURIs += "DefaultItemSecurityString,";
		base.ColumnURIs += "IsItemSecurityOverridableString";
		base.ColumnWidths = "40%, 20%, 20%, 20%";
		RowNumberForEachItem = 1;
		base.ColumnNumberForEachItem = 4;
		base.EnableGroupTypeInGroupbyTitle = false;
		base.GroupByList = StringResourceManager.GetString(LocStringId.QuickLinks_Group_Text) + ", ";
		base.GroupByList += "GroupName; ";
		base.MaxGroupPreviewNum = -1;
		base.MaxMatchingItemsNumber = -1;
		base.FixLayout = false;
		base.OnInit(sender, e);
	}

	public override void CreateCustomMenu()
	{
		base.CreateCustomMenu();
		string script = "\r\nfunction Custom_AddListMenuItems(menu, ctx)\r\n{\r\n  CAMOpt(menu, '" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.PrivacyPolicy_EditECB_Text)) + "', 'EditPolicyItem();', '" + SPHttpUtility.EcmaScriptStringLiteralEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "edititem.gif")) + "');\r\n  return true;\r\n}\r\n\r\nfunction EditPolicyItem()\r\n{\r\n    document.location.href = currentItemID; \r\n}\r\n";
		SPPageContentManager.RegisterStartupScript(Page, GetType(), "__CustomMenu__", script);
	}

	protected override string GenerateMenuButtonHtmlForItem(DataRow oneDataRow, int iRow, string strHtmlInECB)
	{
		HtmlMenuButton htmlMenuButton = new HtmlMenuButton();
		htmlMenuButton.ID = PrefixPartSpecificID(oneDataRow["Id"].ToString());
		htmlMenuButton.DisplayHtml = strHtmlInECB;
		htmlMenuButton.UseWSSMenu = true;
		if (oneDataRow["PropertyName"] != DBNull.Value)
		{
			htmlMenuButton.MenuID = m_MenuProfile.ClientID;
			htmlMenuButton.Parameters.Add("Name", UserProfileGlobal.GetSafeString(oneDataRow["PropertyName"].ToString()));
			htmlMenuButton.Parameters.Add("PolicyMode", "true");
			string safeString = UserProfileGlobal.GetSafeString(oneDataRow["PropertyName"].ToString());
			htmlMenuButton.ItemID = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWebAndTenantCheck, "EditProperty.aspx") + "?PolicyMode=true&Name=" + safeString + "&" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", m_strApplicationId);
		}
		else
		{
			htmlMenuButton.MenuID = m_MenuNormal.ClientID;
			htmlMenuButton.Parameters.Add("Id", UserProfileGlobal.GetSafeString(oneDataRow["Id"].ToString()));
			string safeString2 = UserProfileGlobal.GetSafeString(oneDataRow["Id"].ToString());
			htmlMenuButton.ItemID = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWebAndTenantCheck, "EditPolicy.aspx") + "?PolicyMode=true&Id=" + safeString2 + "&" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", m_strApplicationId);
		}
		return htmlMenuButton.RenderAsHtml();
	}

	protected override void CreateActionMenusTemplates()
	{
		if (PortalContext.Current != null)
		{
			HtmlMenuItem htmlMenuItem = null;
			m_MenuProfile = new HtmlMenu();
			Controls.Add(m_MenuProfile);
			m_MenuProfile.ID = "PolicyMenuProfile";
			htmlMenuItem = new HtmlMenuItem();
			htmlMenuItem.ImageURL = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "edititem.gif");
			htmlMenuItem.ID = "EditPolicy";
			htmlMenuItem.Parameters = "Name,PolicyMode";
			htmlMenuItem.TargetURL = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWebAndTenantCheck, "EditProperty.aspx") + "?" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", m_strApplicationId);
			htmlMenuItem.Text = StringResourceManager.GetString(LocStringId.PrivacyPolicy_EditECB_Text);
			m_MenuProfile.MenuItems.Add(htmlMenuItem);
			m_MenuNormal = new HtmlMenu();
			Controls.Add(m_MenuNormal);
			m_MenuNormal.ID = "PolicyMenuNormal";
			htmlMenuItem = new HtmlMenuItem();
			htmlMenuItem.ImageURL = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "edititem.gif");
			htmlMenuItem.ID = "EditPolicy";
			htmlMenuItem.Parameters = "Id";
			htmlMenuItem.TargetURL = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWebAndTenantCheck, "EditPolicy.aspx") + "?" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", m_strApplicationId);
			htmlMenuItem.Text = StringResourceManager.GetString(LocStringId.PrivacyPolicy_EditECB_Text);
			m_MenuNormal.MenuItems.Add(htmlMenuItem);
		}
	}

	private void RegisterFocusScript(object o, EventArgs a)
	{
		string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "Id");
		if (value != null && value.Length > 0)
		{
			string scriptLiteralToEncode = PrefixPartSpecificID(value);
			string script = "\nobj=document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "');\nif (obj!=null) obj.focus();";
			SPPageContentManager.RegisterStartupScript(Page, GetType(), "__SetFocus__", script);
		}
	}
}
