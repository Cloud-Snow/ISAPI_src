using System;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class UpdateSchedulePage : SearchApplicationScopesPageBase
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected TextBox parentUrlHiddenTextBox;

	protected PageLevelError pageLevelError;

	protected InputFormRadioButton onDemandRadioButton;

	protected InputFormRadioButton automaticRadioButton;

	protected InputFormButtonAtBottom okButton;

	protected InputFormClientButtonAtBottom cancelButton;

	private void Page_Load(object sender, EventArgs e)
	{
		try
		{
			InitScopesManager();
			string text = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.UpdateSchedule_PageTitle_Text));
			pageTitle.Text = text;
			pageHeader.Text = text;
			if (!base.IsPostBack)
			{
				Uri urlReferrer = HttpContext.Current.Request.UrlReferrer;
				if (null != urlReferrer && SPUtility.RedirectValidate(urlReferrer.ToString(), HttpContext.Current))
				{
					parentUrlHiddenTextBox.Text = urlReferrer.ToString();
				}
				else
				{
					parentUrlHiddenTextBox.Text = FormatPageUrlWithSSAId("viewscopes.aspx");
				}
				switch (base.ScopesManager.CompilationScheduleType)
				{
				case ScopesCompilationScheduleType.None:
					onDemandRadioButton.Checked = true;
					SetFocus(onDemandRadioButton);
					break;
				case ScopesCompilationScheduleType.Automatic:
					automaticRadioButton.Checked = true;
					SetFocus(automaticRadioButton);
					break;
				}
			}
			CreateClientScript();
			AttachClientScriptToControls();
			okButton.Click += OkButtonClick;
		}
		catch (UnauthorizedAccessException ex)
		{
			SPUtility.HandleAccessDenied(ex);
		}
	}

	private void DisplayError(string message, bool canRetry)
	{
		pageLevelError.ErrorText = message;
		if (!canRetry)
		{
			onDemandRadioButton.Enabled = false;
			automaticRadioButton.Enabled = false;
		}
	}

	private void CreateClientScript()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                    <script language=\"javascript\">\r\n                        function Cancel()\r\n                        {\r\n                            window.location = document.getElementById('");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(parentUrlHiddenTextBox.ClientID));
		stringBuilder.Append("').value;\r\n                        }\r\n                    </script>");
		Page.ClientScript.RegisterClientScriptBlock(GetType(), "__Cancel__", stringBuilder.ToString());
	}

	private void AttachClientScriptToControls()
	{
		if (SPContext.Current.IsPopUI)
		{
			cancelButton.ClientOnClickScript = "if(null!=window.frameElement) window.frameElement.cancelPopUp();";
		}
		else
		{
			cancelButton.ClientOnClickScript = "Cancel(); return false";
		}
	}

	private void OkButtonClick(object sender, EventArgs args)
	{
		try
		{
			if (onDemandRadioButton.Checked)
			{
				base.ScopesManager.CompilationScheduleType = ScopesCompilationScheduleType.None;
			}
			else if (automaticRadioButton.Checked)
			{
				base.ScopesManager.CompilationScheduleType = ScopesCompilationScheduleType.Automatic;
			}
			base.ScopesManager.Update();
		}
		catch (Exception ex)
		{
			DisplayError(Microsoft.Office.Server.Search.Administration.ScopesUtilities.FormatString(LocStringId.Scopes_Error_CouldNotSave_FormatText, ex.Message), canRetry: true);
		}
		if (SPContext.Current.IsPopUI)
		{
			ScriptManager.RegisterStartupScript(this, GetType(), "__OKBUTTON__", "<script type=\"text/javascript\">\r\n                     var ret ='refreshpanel()';\r\n                     window.frameElement.commonModalDialogClose(1, ret);\r\n                     </script>", addScriptTags: false);
		}
		else if (SPUtility.RedirectValidate(parentUrlHiddenTextBox.Text, HttpContext.Current))
		{
			SPUtility.Redirect(parentUrlHiddenTextBox.Text, SPRedirectFlags.DoNotEndResponse | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
		else
		{
			SPUtility.Redirect(FormatPageUrlWithSSAId("viewscopes.aspx"), SPRedirectFlags.DoNotEndResponse | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
	}
}
