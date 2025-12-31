using System;
using System.Runtime.InteropServices;
using System.Runtime.Remoting;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ContentAccessAccount : SearchApplicationAdminPageBase
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected PageLevelError pageLevelError;

	protected PageLevelError pageLevelWarning;

	protected InputFormTextBox accountTextBox;

	protected InputFormTextBox passwordTextBox;

	protected InputFormTextBox confirmPasswordTextBox;

	protected InputFormCustomValidator accountValidator;

	protected InputFormCustomValidator passwordValidator;

	protected TextBoxLoc hiddenAccountModified;

	private void Page_PreRender(object sender, EventArgs e)
	{
		if (StringSupport.StringCompareInvariantCulture(SPAlternateUrl.ContextUri.Scheme, "https", ignoreCase: true) != 0)
		{
			pageLevelWarning.ErrorText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SvrAdminGeneral_SSL_Not_Used_Warning);
		}
		RegisterScripts();
		pageTitle.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ContentAccessAccount_PageTitle_Text);
		pageHeader.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ContentAccessAccount_PageTitle_Text);
		if (base.IsPostBack)
		{
			return;
		}
		SearchServiceApplication searchServiceApplication = GetCurrentSearchApplication(cached: false);
		if (searchServiceApplication == null)
		{
			SPUtility.Redirect("error.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current, "ErrorText=" + SPEncode.UrlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchSSPSettings_SSPNotCreated_Error)));
			return;
		}
		Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(searchServiceApplication);
		string defaultGatheringAccount = content.DefaultGatheringAccount;
		if (!string.IsNullOrEmpty(defaultGatheringAccount))
		{
			accountTextBox.Text = defaultGatheringAccount;
			passwordTextBox.Text = "randomtext1";
			confirmPasswordTextBox.Text = "randomtext2";
		}
		SetFocus(accountTextBox);
	}

	protected void OnClickOK(object sender, EventArgs e)
	{
		if (hiddenAccountModified.Text == "true")
		{
			string text = accountTextBox.Text;
			string text2 = passwordTextBox.Text;
			string text3 = confirmPasswordTextBox.Text;
			if (text2 != text3)
			{
				passwordValidator.IsValid = false;
				return;
			}
			SearchServiceApplication searchServiceApplication = GetCurrentSearchApplication(cached: false);
			if (searchServiceApplication == null)
			{
				SPUtility.Redirect("error.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current, "ErrorText=" + SPEncode.UrlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchSSPSettings_SSPNotCreated_Error)));
				return;
			}
			Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(searchServiceApplication);
			try
			{
				content.SetDefaultGatheringAccount(text, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SecureStringFromString(text2));
			}
			catch (RemotingException)
			{
				accountValidator.IsValid = false;
				accountValidator.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ContentAccessAccount_InvalidLogin_Error);
				return;
			}
			catch (COMException)
			{
				accountValidator.IsValid = false;
				accountValidator.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ContentAccessAccount_InvalidLogin_Error);
				return;
			}
		}
		if (SPContext.Current.IsPopUI)
		{
			ScriptManager.RegisterStartupScript(this, GetType(), "__OKBUTTON__", "<script type=\"text/javascript\">\r\n                     var ret ='refreshpanel()';\r\n                     window.frameElement.commonModalDialogClose(1, ret);\r\n                     </script>", addScriptTags: false);
		}
		else
		{
			SPUtility.Redirect(FormatPageUrlWithSSAId("/searchadministration.aspx"), SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
	}

	protected void OnClickCancel(object sender, EventArgs e)
	{
		if (SPContext.Current.IsPopUI)
		{
			ScriptManager.RegisterStartupScript(this, GetType(), "__CANCELBUTTON__", "<script type=\"text/javascript\">\r\n                     if(null!=window.frameElement) window.frameElement.cancelPopUp();\r\n                     </script>", addScriptTags: false);
		}
		else
		{
			SPUtility.Redirect(FormatPageUrlWithSSAId("/searchadministration.aspx"), SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
	}

	private void RegisterScripts()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                <script language='javascript'>");
		stringBuilder.Append("\r\n                    function OnChangeAccountInfo()\r\n                    {\r\n                        document.getElementById('");
		stringBuilder.Append(hiddenAccountModified.ClientID);
		stringBuilder.Append("').setAttribute('value', 'true');\r\n                    }\r\n                </script>");
		base.ClientScript.RegisterClientScriptBlock(GetType(), "__ContentAccessAccountScripts__", stringBuilder.ToString());
	}
}
