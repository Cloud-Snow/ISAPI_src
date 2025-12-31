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
public class SearchAppPause : SearchApplicationAdminPageBase
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected InputFormButtonAtBottom pauseResumeButton;

	protected InputFormClientButtonAtBottom cmdCancel;

	protected InputFormSection SSAPauseSection;

	protected InputFormSectionHelpArea SSAPauseSectionTitle;

	protected InputFormSectionHelpText SSAPauseSectionDescription;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		UpdateUI();
	}

	protected void Page_PreRender(object sender, EventArgs e)
	{
		SearchServiceApplication searchServiceApplication = GetCurrentSearchApplication(cached: false);
		RegisterScripts();
		if ((searchServiceApplication.IsPaused() & 0x80) != 0)
		{
			string text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchAppPause_PageTitle_LabelResume), new object[1] { base.CurrentSearchApplication.Name }));
			pageTitle.Text = text;
			pageHeader.Text = text;
		}
		else
		{
			string text2 = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchAppPause_PageTitle_LabelPause), new object[1] { base.CurrentSearchApplication.Name }));
			pageTitle.Text = text2;
			pageHeader.Text = text2;
		}
		string arg = FormatPageUrlWithSSAId("/SearchAdministration.aspx");
		string clientOnClickScript = $"window.location='{arg}'";
		cmdCancel.ClientOnClickScript = clientOnClickScript;
	}

	protected void OnClickPause(object sender, EventArgs e)
	{
		SearchServiceApplication searchServiceApplication = GetCurrentSearchApplication(cached: false);
		using SPLongOperation sPLongOperation = new SPLongOperation(Page);
		sPLongOperation.Begin();
		searchServiceApplication.Pause();
		sPLongOperation.End(SearchApplicationAdminPageBase.FormatPageUrl("/searchadministration.aspx", searchServiceApplication), SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current, string.Empty);
	}

	protected void OnClickResume(object sender, EventArgs e)
	{
		SearchServiceApplication searchServiceApplication = GetCurrentSearchApplication(cached: false);
		using SPLongOperation sPLongOperation = new SPLongOperation(Page);
		sPLongOperation.Begin();
		searchServiceApplication.Resume();
		sPLongOperation.End(SearchApplicationAdminPageBase.FormatPageUrl("/searchadministration.aspx", searchServiceApplication), SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current, string.Empty);
	}

	private void RegisterScripts()
	{
		SearchServiceApplication searchServiceApplication = GetCurrentSearchApplication(cached: false);
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                <script language='javascript'>");
		stringBuilder.Append("\r\n                    function OnPause()\r\n                    {\r\n                        return confirm('");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchAppPause_PausePrompt_Label), new object[1] { base.CurrentSearchApplication.Name })));
		stringBuilder.Append("');\r\n                    }");
		stringBuilder.Append("\r\n                    function OnResume()\r\n                    {\r\n                        return confirm('");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchAppPause_ResumePrompt_Label), new object[1] { base.CurrentSearchApplication.Name })));
		stringBuilder.Append("');\r\n                    }");
		stringBuilder.Append("\r\n                    function OnLoad()\r\n                    {\r\n                        document.getElementById('");
		stringBuilder.Append(pauseResumeButton.ClientID);
		if ((searchServiceApplication.IsPaused() & 0x80) != 0)
		{
			stringBuilder.Append("').onclick = function()\r\n                            {\r\n                                return OnResume();\r\n                            }\r\n                    }\r\n\r\n                    // append an onload event handler\r\n                    if (_spBodyOnLoadFunctionNames == null)\r\n                    {\r\n                        _spBodyOnLoadFunctionNames = new Array();\r\n                    }\r\n                    _spBodyOnLoadFunctionNames.push('OnLoad');\r\n\r\n                </script>");
		}
		else
		{
			stringBuilder.Append("').onclick = function()\r\n                            {\r\n                                return OnPause();\r\n                            }\r\n                    }\r\n\r\n                    // append an onload event handler\r\n                    if (_spBodyOnLoadFunctionNames == null)\r\n                    {\r\n                        _spBodyOnLoadFunctionNames = new Array();\r\n                    }\r\n                    _spBodyOnLoadFunctionNames.push('OnLoad');\r\n\r\n                </script>");
		}
		base.ClientScript.RegisterClientScriptBlock(GetType(), "__SearchAppPauseScripts__", stringBuilder.ToString());
	}

	private void UpdateUI()
	{
		SearchServiceApplication searchServiceApplication = GetCurrentSearchApplication(cached: false);
		if ((searchServiceApplication.IsPaused() & 0x80) != 0)
		{
			pauseResumeButton.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchAppPause_Resume_Label);
			pauseResumeButton.Click += OnClickResume;
			pauseResumeButton.AccessKey = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAppPause_Resume_AccessKey);
			SSAPauseSectionTitle.Title = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAppPause_ResumeSection_Label);
			SSAPauseSectionDescription.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAppPause_ResumeSectionHelp_Label);
		}
		else
		{
			pauseResumeButton.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchAppPause_Pause_Label);
			pauseResumeButton.Click += OnClickPause;
			pauseResumeButton.AccessKey = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAppPause_Pause_AccessKey);
			SSAPauseSectionTitle.Title = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAppPause_PauseSection_Label);
			SSAPauseSectionDescription.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAppPause_PauseSectionHelp_Label);
		}
	}
}
