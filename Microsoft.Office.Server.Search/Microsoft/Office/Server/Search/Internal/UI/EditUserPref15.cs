using System;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class EditUserPref15 : LayoutsPageBase
{
	protected InputFormCheckBox CheckBoxQuerySuggest;

	protected InputFormCheckBox CheckBoxPersonalSuggest;

	protected InputFormRadioButton RadioButtonOpenInClient;

	protected InputFormRadioButton RadioButtonOpenInBrowser;

	protected HyperLink UserLanguageSettings;

	protected HyperLink UserAlertsSettings;

	protected Button BtnClearHistory;

	private UserPreference Preference
	{
		get
		{
			UserPreference userPreference = ViewState["UserPreference"] as UserPreference;
			if (userPreference == null)
			{
				userPreference = UserPreference.GetUserPreference(lookupFromCache: false);
				ViewState["UserPreference"] = userPreference;
			}
			return userPreference;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		if (Page.IsPostBack)
		{
			SPUtility.ValidateFormDigest();
		}
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(CheckBoxQuerySuggest, "CheckBoxQuerySuggest");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(CheckBoxPersonalSuggest, "CheckBoxPersonalSuggest");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(RadioButtonOpenInClient, "RadioButtonOpenInClient");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(RadioButtonOpenInBrowser, "RadioButtonOpenInBrowser");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(UserLanguageSettings, "UserLanguageSettings");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(UserAlertsSettings, "UserAlertsSettings");
		if (!base.IsPostBack)
		{
			SPWeb web = SPContext.Current.Web;
			UserLanguageSettings.NavigateUrl = Microsoft.Office.Server.Search.WebControls.SearchCommon.GetUserAdvancedLanguageSettingsUrl();
			string strUrl = SPUtility.GetWebLayoutsFolder(web) + "MySubs.aspx";
			strUrl = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.AppendQueryStringParameterToUrl(strUrl, "SearchAlerts", "1");
			UserAlertsSettings.NavigateUrl = strUrl;
			CheckBoxQuerySuggest.Checked = Preference.IsSettingEnabled(UserPreference.Settings.ShowPrequerySuggestion);
			CheckBoxPersonalSuggest.Checked = Preference.IsSettingEnabled(UserPreference.Settings.ShowPersonalSuggestions);
			if (Preference.IsSettingEnabled(UserPreference.Settings.OpenDocumentsInClient))
			{
				RadioButtonOpenInClient.Checked = true;
			}
			else
			{
				RadioButtonOpenInBrowser.Checked = true;
			}
			CheckBoxQuerySuggest.Focus();
		}
		RegisterScripts();
		base.OnLoad(e);
	}

	protected void BtnSave_Click(object sender, EventArgs e)
	{
		Save();
		Redirect();
	}

	protected void BtnCancel_Click(object sender, EventArgs e)
	{
		Redirect();
	}

	protected void BtnClearHistory_Click(object sender, EventArgs e)
	{
		UserPreference.ClearUserClickHistory(Preference);
	}

	private static void Redirect()
	{
		SPUtility.Redirect("settings.aspx", SPRedirectFlags.RelativeToLayoutsPage | SPRedirectFlags.UseSource | SPRedirectFlags.DoNotEncodeUrl | SPRedirectFlags.RetainUrlHash, HttpContext.Current);
	}

	private void RegisterScripts()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                    function OnClearHistory()\r\n                    {\r\n                        return confirm('");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditUserPref_ClearHistoryPrompt_Text)));
		stringBuilder.Append("');\r\n                    }");
		stringBuilder.Append("\r\n                    function OnLoad()\r\n                    {\r\n                        document.getElementById('");
		stringBuilder.Append(BtnClearHistory.ClientID);
		stringBuilder.Append("').onclick = function()\r\n                            {\r\n                                return OnClearHistory();\r\n                            }\r\n                    }\r\n\r\n                    // append an onload event handler\r\n                    if (_spBodyOnLoadFunctionNames == null)\r\n                    { \r\n                        _spBodyOnLoadFunctionNames = new Array();\r\n                    }\r\n                    _spBodyOnLoadFunctionNames.push('OnLoad');\r\n            ");
		SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "__EditUserPrefScripts__", stringBuilder.ToString());
	}

	private void Save()
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(Preference, "this.Preference");
		if (CheckBoxQuerySuggest.Checked)
		{
			Preference.EnableSetting(UserPreference.Settings.ShowPrequerySuggestion);
		}
		else
		{
			Preference.DisableSetting(UserPreference.Settings.ShowPrequerySuggestion);
		}
		if (CheckBoxPersonalSuggest.Checked)
		{
			Preference.EnableSetting(UserPreference.Settings.ShowPersonalSuggestions);
		}
		else
		{
			Preference.DisableSetting(UserPreference.Settings.ShowPersonalSuggestions);
		}
		if (RadioButtonOpenInBrowser.Checked)
		{
			Preference.DisableSetting(UserPreference.Settings.OpenDocumentsInClient);
		}
		else
		{
			Preference.EnableSetting(UserPreference.Settings.OpenDocumentsInClient);
		}
		UserPreference.SetUserPreference(Preference);
	}
}
