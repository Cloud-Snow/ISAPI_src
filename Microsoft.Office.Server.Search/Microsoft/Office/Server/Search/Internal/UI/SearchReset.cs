using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SearchReset : SearchApplicationAdminPageBase
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected InputFormButtonAtBottom resetButton;

	protected InputFormClientButtonAtBottom cmdCancel;

	protected InputFormCheckBox disableAlertsCheckbox;

	protected InputFormSection SSAResetSection;

	protected InputFormSectionFieldArea SSAResetSectionFieldArea;

	protected InputFormSectionHelpText SSAResetSectionHelpText;

	private void Page_PreRender(object sender, EventArgs e)
	{
		SearchServiceApplication searchServiceApplication = GetCurrentSearchApplication(cached: false);
		RegisterScripts();
		string text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchReset_PageTitle_Label), new object[1] { base.CurrentSearchApplication.Name }));
		pageTitle.Text = text;
		pageHeader.Text = text;
		string arg = FormatPageUrlWithSSAId("/SearchAdministration.aspx");
		string clientOnClickScript = $"window.location='{arg}'";
		cmdCancel.ClientOnClickScript = clientOnClickScript;
		string text2 = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchReset_ResetSectionHelp_Label_Main), new object[1] { searchServiceApplication.AlertsEnabled ? Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchReset_ResetSectionHelp_Label_Optional) : "" });
		SSAResetSectionHelpText.Text = text2;
		SSAResetSectionFieldArea.Visible = searchServiceApplication.AlertsEnabled;
	}

	protected void OnClickReset(object sender, EventArgs e)
	{
		SearchServiceApplication searchServiceApplication = GetCurrentSearchApplication(cached: false);
		using SPLongOperation sPLongOperation = new SPLongOperation(this);
		sPLongOperation.Begin();
		searchServiceApplication.Reset(searchServiceApplication.AlertsEnabled && disableAlertsCheckbox.Checked);
		sPLongOperation.End(FormatPageUrlWithSSAId("/searchadministration.aspx"), SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current, string.Empty);
	}

	private void RegisterScripts()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                <script language='javascript'>");
		stringBuilder.Append("\r\n                    function OnReset()\r\n                    {\r\n                        return confirm('");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchReset_ResetPrompt_Label)));
		stringBuilder.Append("');\r\n                    }");
		stringBuilder.Append("\r\n                    function OnLoad()\r\n                    {\r\n                        document.getElementById('");
		stringBuilder.Append(resetButton.ClientID);
		stringBuilder.Append("').onclick = function()\r\n                            {\r\n                                return OnReset();\r\n                            }\r\n                    }\r\n\r\n                    // append an onload event handler\r\n                    if (_spBodyOnLoadFunctionNames == null)\r\n                    {\r\n                        _spBodyOnLoadFunctionNames = new Array();\r\n                    }\r\n                    _spBodyOnLoadFunctionNames.push('OnLoad');\r\n\r\n                </script>");
		base.ClientScript.RegisterClientScriptBlock(GetType(), "__SearchResetScripts__", stringBuilder.ToString());
	}
}
