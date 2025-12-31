using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SearchProxy : SearchCentralAdminPageBase
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected InputFormRadioButton noProxyServer;

	protected InputFormRadioButton useProxyServer;

	protected InputFormTextBox proxyAddress;

	protected InputFormTextBox proxyPort;

	protected InputFormCheckBox bypassProxyServer;

	protected InputFormTextBox ignoreProxyList;

	protected InputFormCustomValidator ignoreProxyListValidator;

	protected InputFormCheckBox useProxyForFederation;

	private void Page_PreRender(object sender, EventArgs e)
	{
		if (base.Request.QueryString["sa"] != null)
		{
			SearchServiceApplication currentSearchApplication = SearchApplicationAdminPageBase.GetCurrentSearchApplication(HttpContext.Current.Request, cached: false);
			if (currentSearchApplication == null)
			{
				throw new SearchApplicationNotSelectedException();
			}
			Microsoft.Office.Server.Search.Query.UserVerification.ThrowIfNotSearchAdmin(currentSearchApplication);
		}
		RegisterScripts();
		pageTitle.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditSearchProxy_PageTitle_Label);
		pageHeader.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditSearchProxy_PageTitle_Label);
		if (base.IsPostBack)
		{
			return;
		}
		noProxyServer.Checked = false;
		useProxyServer.Checked = false;
		useProxyForFederation.Checked = SearchService.Service.UseCrawlProxyForFederation;
		if (SearchService.Service.ProxyType == ProxyType.Proxy && SearchService.Service.WebProxy.Address != null)
		{
			useProxyServer.Checked = true;
			proxyAddress.Text = SearchService.Service.WebProxy.Address.Scheme + "://" + SearchService.Service.WebProxy.Address.Host;
			proxyPort.Text = SearchService.Service.WebProxy.Address.Port.ToString(NumberFormatInfo.CurrentInfo);
			bypassProxyServer.Checked = SearchService.Service.WebProxy.BypassProxyOnLocal;
			if (SearchService.Service.WebProxy.BypassList.Length > 0)
			{
				char[] trimChars = new char[1] { ';' };
				StringBuilder stringBuilder = new StringBuilder();
				string[] bypassList = SearchService.Service.WebProxy.BypassList;
				foreach (string text in bypassList)
				{
					stringBuilder.Append(text.Trim(trimChars));
					stringBuilder.Append(";");
				}
				ignoreProxyList.Text = stringBuilder.ToString();
			}
			SetFocus(useProxyServer);
		}
		else
		{
			noProxyServer.Checked = true;
			SetFocus(noProxyServer);
		}
	}

	protected void OnClickOK(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			return;
		}
		if (noProxyServer.Checked)
		{
			SearchService.Service.ProxyType = ProxyType.Direct;
			SearchService.Service.WebProxy.Address = null;
			SearchService.Service.WebProxy.BypassProxyOnLocal = false;
			SearchService.Service.WebProxy.BypassList = new string[0];
			SearchService.Service.UseCrawlProxyForFederation = false;
		}
		else
		{
			SearchService.Service.ProxyType = ProxyType.Proxy;
			SearchService.Service.WebProxy.Address = new Uri(proxyAddress.Text + ":" + proxyPort.Text);
			SearchService.Service.WebProxy.BypassProxyOnLocal = bypassProxyServer.Checked;
			string text = ignoreProxyList.Text;
			if (string.IsNullOrEmpty(text))
			{
				SearchService.Service.WebProxy.BypassList = new string[0];
			}
			else
			{
				string[] array = text.Split(new char[1] { ';' }, StringSplitOptions.RemoveEmptyEntries);
				for (int i = 0; i < array.Length; i++)
				{
					array[i] = ";" + array[i];
				}
				SearchService.Service.WebProxy.BypassList = array;
			}
			SearchService.Service.UseCrawlProxyForFederation = useProxyForFederation.Checked;
		}
		SearchService.Service.Update();
		if (SPContext.Current.IsPopUI)
		{
			ScriptManager.RegisterStartupScript(this, GetType(), "__OKBUTTON__", "<script type=\"text/javascript\">\r\n                     var ret ='refreshpanel()';\r\n                     window.frameElement.commonModalDialogClose(1, ret);\r\n                     </script>", addScriptTags: false);
		}
		else if (base.Request.QueryString["sa"] != null)
		{
			SPUtility.Redirect("/searchadministration.aspx?appid=" + SearchApplicationAdminPageBase.GetCurrentSearchApplicationId(base.Request).ToString(), SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
		else
		{
			SPUtility.Redirect("/searchfarmdashboard.aspx", SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
	}

	protected void OnClickCancel(object sender, EventArgs e)
	{
		if (SPContext.Current.IsPopUI)
		{
			ScriptManager.RegisterStartupScript(this, GetType(), "__CANCELBUTTON__", "<script type=\"text/javascript\">\r\n                     if(null!=window.frameElement) window.frameElement.cancelPopUp();\r\n                     </script>", addScriptTags: false);
		}
		else if (base.Request.QueryString["sa"] != null)
		{
			SPUtility.Redirect("/searchadministration.aspx?appid=" + SearchApplicationAdminPageBase.GetCurrentSearchApplicationId(base.Request).ToString(), SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
		else
		{
			SPUtility.Redirect("/searchfarmdashboard.aspx", SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
	}

	private void RegisterScripts()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                <script language='javascript'>\r\n                    function EnableProxySettings(enable)\r\n                    {\r\n                        document.getElementById('" + proxyAddress.ClientID + "').disabled = !enable;\r\n                        document.getElementById('" + proxyPort.ClientID + "').disabled = !enable;\r\n                        document.getElementById('" + bypassProxyServer.ClientID + "').disabled = !enable;\r\n                        document.getElementById('" + ignoreProxyList.ClientID + "').disabled = !enable;\r\n                        document.getElementById('" + useProxyForFederation.ClientID + "').disabled = !enable;\r\n\r\n                    }");
		stringBuilder.Append("\r\n                        if (_spBodyOnLoadFunctionNames == null)\r\n                        { \r\n                            _spBodyOnLoadFunctionNames = new Array();\r\n                        }\r\n                        _spBodyOnLoadFunctionNames.push('OnLoad');\r\n\r\n                        function OnLoad()\r\n                        {\r\n                            EnableProxySettings(document.getElementById('" + useProxyServer.ClientID + "').checked);\r\n                        }\r\n                </script>");
		base.ClientScript.RegisterClientScriptBlock(GetType(), "__EditFarmSettingsScripts__", stringBuilder.ToString());
	}

	public void ValidateProxyAddress(object source, ServerValidateEventArgs args)
	{
		args.IsValid = true;
		if (!useProxyServer.Checked)
		{
			return;
		}
		string text = proxyAddress.Text;
		if (text.Length > 1024)
		{
			args.IsValid = false;
			return;
		}
		if (string.Compare(text, "http://", StringComparison.OrdinalIgnoreCase) == 0)
		{
			args.IsValid = false;
			return;
		}
		Uri uri = null;
		try
		{
			uri = new Uri(proxyAddress.Text);
		}
		catch (UriFormatException)
		{
			text = "http://" + text;
			try
			{
				uri = new Uri(text);
			}
			catch
			{
				args.IsValid = false;
				return;
			}
			proxyAddress.Text = "http://" + proxyAddress.Text;
		}
		catch
		{
			args.IsValid = false;
			return;
		}
		if (uri.PathAndQuery != "/")
		{
			args.IsValid = false;
		}
		else if (!string.IsNullOrEmpty(proxyPort.Text) && ValidProxyPort())
		{
			try
			{
				uri = new Uri(text + ":" + proxyPort.Text);
			}
			catch
			{
				args.IsValid = false;
			}
		}
	}

	public void ValidateProxyPort(object source, ServerValidateEventArgs args)
	{
		if (useProxyServer.Checked)
		{
			args.IsValid = ValidProxyPort();
		}
		else
		{
			args.IsValid = true;
		}
	}

	private bool ValidProxyPort()
	{
		if (!string.IsNullOrEmpty(proxyPort.Text))
		{
			int result = 0;
			if (!int.TryParse(proxyPort.Text, out result))
			{
				return false;
			}
			if (result < 0)
			{
				return false;
			}
		}
		return true;
	}

	public void ValidateIgnoreProxyList(object source, ServerValidateEventArgs args)
	{
		args.IsValid = true;
		if (!useProxyServer.Checked || string.IsNullOrEmpty(ignoreProxyList.Text))
		{
			return;
		}
		string text = string.Empty;
		string[] array = ignoreProxyList.Text.Split(';');
		try
		{
			for (int i = 0; i < array.Length; i++)
			{
				text = array[i];
				if (text.Length >= 255)
				{
					args.IsValid = false;
					ignoreProxyListValidator.ErrorMessage = string.Format(CultureInfo.CurrentCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditFarmSettings_IgnoreProxyAddressTooLong_Error), new object[1] { text });
					break;
				}
				new Regex(";" + text);
			}
		}
		catch
		{
			args.IsValid = false;
			ignoreProxyListValidator.ErrorMessage = string.Format(CultureInfo.CurrentCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditFarmSettings_InvalidIgnoreProxyAddress_Error), new object[1] { text });
		}
	}
}
