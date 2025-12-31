using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class EnhancedSearch : SearchAdminPageBase
{
	protected PageLevelError pageLevelError;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox urlTextBox;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton urlDefaultButton;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton urlCustomButton;

	protected DropDownList siteDropDownMode;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox siteSearchResultPageURL;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator urlCustomError;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator siteSearchResultPageUrlError;

	protected Literal pageTitle;

	protected Literal pageHeader;

	private SPWeb _rootWeb;

	private List<DropDownModesEx> dropDownModesThatCanUseResultPage = new List<DropDownModesEx>
	{
		DropDownModesEx.HideScopeDD_DefaultContextual,
		DropDownModesEx.ShowDD,
		DropDownModesEx.ShowDD_DefaultURL,
		DropDownModesEx.ShowDD_DefaultContextual
	};

	private bool CanSpecifyResultsPage(DropDownModesEx mode)
	{
		return dropDownModesThatCanUseResultPage.Contains(mode);
	}

	private bool CanSpecifyResultsPage(string modeAsString)
	{
		return CanSpecifyResultsPage((DropDownModesEx)Enum.Parse(typeof(DropDownModesEx), modeAsString));
	}

	private string CreateCheckDropDownModeJS(string varName)
	{
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = true;
		foreach (DropDownModesEx item in dropDownModesThatCanUseResultPage)
		{
			if (flag)
			{
				flag = false;
			}
			else
			{
				stringBuilder.Append(" || ");
			}
			stringBuilder.Append(varName);
			stringBuilder.Append(" === '");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(item.ToString()));
			stringBuilder.Append("'");
		}
		return stringBuilder.ToString();
	}

	public EnhancedSearch()
	{
		_rootWeb = SPContext.Current.Site.RootWeb;
	}

	private void Page_PreRender(object sender, EventArgs e)
	{
		pageTitle.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EnhancedSearch_PageTitle_Text);
		pageHeader.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EnhancedSearch_PageHeader_Text);
		if (SearchAdminPageBase.IsCentralAdministrationSite(SPContext.Current.Site))
		{
			pageLevelError.ErrorText = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdmin_AdminSite_Warning_Text);
		}
		if (_rootWeb.AllProperties.Contains("SRCH_ENH_FTR_URL") && !string.IsNullOrEmpty((string)_rootWeb.AllProperties["SRCH_ENH_FTR_URL"]))
		{
			urlCustomButton.Checked = true;
			urlTextBox.Text = (string)_rootWeb.AllProperties["SRCH_ENH_FTR_URL"];
		}
		else
		{
			urlDefaultButton.Checked = true;
		}
		if (string.IsNullOrEmpty(urlTextBox.ExampleText))
		{
			urlTextBox.ExampleText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EnhancedSearchUrl_CustomExample_Text);
		}
		urlCustomButton.Attributes["onclick"] = "CheckRadioButton()";
		urlDefaultButton.Attributes["onclick"] = "CheckRadioButton()";
		siteDropDownMode.Attributes["onchange"] = "SiteDropDownModeOnChange(this)";
		Array values = Enum.GetValues(typeof(DropDownModesEx));
		siteDropDownMode.Items.Clear();
		foreach (DropDownModesEx item in values)
		{
			string dropDownModeDescription = SearchBoxEx.GetDropDownModeDescription(item);
			if (!string.IsNullOrEmpty(dropDownModeDescription))
			{
				siteDropDownMode.Items.Add(new ListItem(dropDownModeDescription, item.ToString()));
			}
		}
		if (_rootWeb.AllProperties.Contains("SRCH_SITE_DROPDOWN_MODE") && !string.IsNullOrEmpty((string)_rootWeb.AllProperties["SRCH_SITE_DROPDOWN_MODE"]))
		{
			siteDropDownMode.SelectedValue = _rootWeb.AllProperties["SRCH_SITE_DROPDOWN_MODE"].ToString();
		}
		else
		{
			siteDropDownMode.SelectedValue = SearchBoxEx.DefaultDropDownModeFromSite.ToString();
		}
		if (_rootWeb.AllProperties.Contains("SRCH_TRAGET_RESULTS_PAGE") && !string.IsNullOrEmpty((string)_rootWeb.AllProperties["SRCH_TRAGET_RESULTS_PAGE"]))
		{
			siteSearchResultPageURL.Text = _rootWeb.AllProperties["SRCH_TRAGET_RESULTS_PAGE"].ToString();
		}
		else
		{
			siteSearchResultPageURL.Text = SPUtility.ConcatUrls(_rootWeb.ServerRelativeUrl, SPUtility.ConcatUrls(SPUtility.ContextLayoutsFolder, "OSSSearchResults.aspx"));
		}
		RegisterScripts();
	}

	private void RegisterScripts()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                <script language='javascript'>");
		stringBuilder.Append("\r\n            \r\n                    // append an onload event handler\r\n                    var _onload = window.onload;\r\n                    if(typeof window.onload == 'function')\r\n                    {\r\n                        window.onload = function()\r\n                            {                                \r\n                                _onload();\r\n                                CheckRadioButton();\r\n                                SiteDropDownModeOnChange(null);\r\n                            }\r\n                    }\r\n                    else\r\n                    {\r\n                        window.onload = function()\r\n                            {                                \r\n                                eval(_onload);\r\n                                CheckRadioButton();\r\n                                SiteDropDownModeOnChange(null);\r\n                            }\r\n                    }");
		stringBuilder.Append("\r\n                    function CheckRadioButton()\r\n                    {                        \r\n                        var radio =  document.getElementById('");
		stringBuilder.Append(urlCustomButton.ClientID);
		stringBuilder.Append("');\r\n                        var text = document.getElementById('");
		stringBuilder.Append(urlTextBox.ClientID);
		stringBuilder.Append("');\r\n                        if(radio.checked)\r\n                        {\r\n                            if(text) text.disabled = false;                            \r\n                        }\r\n                        else\r\n                        {\r\n                            if(text) text.disabled = true;\r\n                        }\r\n                    }\r\n                    function SiteDropDownModeOnChange(selectObj)\r\n                    {\r\n                        if (selectObj === null)\r\n                        {\r\n                            selectObj = document.getElementById('");
		stringBuilder.Append(siteDropDownMode.ClientID);
		stringBuilder.Append("');\r\n                        }\r\n                        var index = selectObj.selectedIndex; \r\n                        var siteSearchResultPageURL = document.getElementById('");
		stringBuilder.Append(siteSearchResultPageURL.ClientID);
		stringBuilder.Append("');\r\n                        if (index != -1)\r\n                        {\r\n                            var selectedValue = selectObj.options[index].value;\r\n                            if (" + CreateCheckDropDownModeJS("selectedValue") + ")\r\n                            {\r\n                                siteSearchResultPageURL.disabled = false;\r\n                            }\r\n                            else\r\n                            {\r\n                                siteSearchResultPageURL.disabled = true;\r\n                            }\r\n                            return;\r\n                        }\r\n                        siteSearchResultPageURL.disabled = true;\r\n                    }\r\n");
		stringBuilder.Append("   </script>");
		base.ClientScript.RegisterClientScriptBlock(GetType(), "__EnhancedSearchScripts__", stringBuilder.ToString());
	}

	protected override void OnLoad(EventArgs e)
	{
		ScriptLink.RegisterScriptAfterUI(Page, "sp.js", localizable: false);
		base.OnLoad(e);
	}

	protected void OnClickCancel(object sender, EventArgs e)
	{
		SPUtility.Redirect("settings.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
	}

	protected void OnClickOK(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			return;
		}
		bool flag = true;
		if (urlCustomButton.Checked && string.IsNullOrEmpty(urlTextBox.Text.Trim()))
		{
			urlCustomError.IsValid = false;
			urlCustomError.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.DmWorkspace_MissingFieldValue_Error);
			flag = false;
		}
		if (CanSpecifyResultsPage(siteDropDownMode.SelectedValue) && string.IsNullOrEmpty(siteSearchResultPageURL.Text.Trim()))
		{
			siteSearchResultPageUrlError.IsValid = false;
			siteSearchResultPageUrlError.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.DmWorkspace_MissingFieldValue_Error);
			flag = false;
		}
		if (flag)
		{
			if (urlCustomButton.Checked)
			{
				_rootWeb.AllProperties["SRCH_ENH_FTR_URL"] = urlTextBox.Text.Trim();
			}
			else
			{
				_rootWeb.AllProperties["SRCH_ENH_FTR_URL"] = null;
			}
			_rootWeb.AllProperties["SRCH_SITE_DROPDOWN_MODE"] = siteDropDownMode.SelectedValue;
			if (CanSpecifyResultsPage(siteDropDownMode.SelectedValue))
			{
				_rootWeb.AllProperties["SRCH_TRAGET_RESULTS_PAGE"] = siteSearchResultPageURL.Text;
			}
			else
			{
				_rootWeb.AllProperties["SRCH_TRAGET_RESULTS_PAGE"] = null;
			}
			_rootWeb.Update();
			SPUtility.Redirect("settings.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
		}
	}
}
