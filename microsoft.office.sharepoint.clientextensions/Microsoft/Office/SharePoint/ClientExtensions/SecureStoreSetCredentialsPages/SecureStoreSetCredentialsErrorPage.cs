using System;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.SecureStoreSetCredentialsPages;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SecureStoreSetCredentialsErrorPage : LayoutsPageBase
{
	protected PageLevelError pageLevelError;

	protected EncodedLiteral EncodedLiteralError;

	protected LinkButton ButtonOK;

	protected Image ImageBack;

	protected Button OkButton;

	protected bool IsRedirectionEnabled => SecureStoreSetCredentials.GetRedirectionEnabled(Page);

	protected override void OnInit(EventArgs e)
	{
		if (SPUtility.ContextCompatibilityLevel == 14)
		{
			DialogMaster dialogMaster = (DialogMaster)Page.Master;
			dialogMaster.OkButton.Visible = false;
			dialogMaster.OkButton.Click += OkButton_Click;
		}
		else
		{
			OkButton.Visible = false;
		}
		base.OnInit(e);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		string stringFromContextOrQueryString = GetStringFromContextOrQueryString("ErrorText");
		EncodedLiteralError.Text = SPHttpUtility.NoEncode(stringFromContextOrQueryString);
		if (!IsRedirectionEnabled)
		{
			ButtonOK.Visible = false;
			ImageBack.Visible = false;
		}
	}

	protected void CancelButton_Click(object sender, EventArgs e)
	{
		if (SPContext.Current.IsPopUI)
		{
			SecureStoreSetCredentialsSslWarning.RegisterScriptToCloseDialog(Page, returnOne: false);
		}
	}

	protected void OkButton_Click(object sender, EventArgs e)
	{
		if (SPContext.Current.IsPopUI)
		{
			SecureStoreSetCredentialsSslWarning.RegisterScriptToCloseDialog(Page, returnOne: true);
		}
	}

	private string GetStringFromContextOrQueryString(string key)
	{
		string text = null;
		if (Context.Items[key] is string result)
		{
			return result;
		}
		return base.Request.QueryString[key];
	}

	public SecureStoreSetCredentialsErrorPage()
	{
	}
}
