using System;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.SecureStoreSetCredentialsPages;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SecureStoreSetCredentialsSslWarning : LayoutsPageBase
{
	protected PageLevelError pageLevelError;

	protected ButtonSection BtnSectionBottom;

	protected LinkButton ButtonOK;

	protected Image ImageBack;

	protected Button OkButton;

	protected bool IsRedirectionEnabled => SecureStoreSetCredentials.GetRedirectionEnabled(Page);

	protected override void OnInit(EventArgs e)
	{
		if (SPUtility.ContextCompatibilityLevel == 14)
		{
			DialogMaster dialogMaster = (DialogMaster)Page.Master;
			dialogMaster.OkButton.Click += OkButton_Click;
			dialogMaster.OkButton.Visible = false;
		}
		else
		{
			OkButton.Visible = false;
		}
		base.OnInit(e);
	}

	protected void CancelButton_Click(object sender, EventArgs e)
	{
		if (SPContext.Current.IsPopUI)
		{
			RegisterScriptToCloseDialog(Page, returnOne: false);
		}
	}

	protected void OkButton_Click(object sender, EventArgs e)
	{
		if (SPContext.Current.IsPopUI)
		{
			RegisterScriptToCloseDialog(Page, returnOne: true);
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!IsRedirectionEnabled)
		{
			ButtonOK.Visible = false;
			ImageBack.Visible = false;
		}
	}

	internal static void RegisterScriptToCloseDialog(Page page, bool returnOne)
	{
		ScriptLink.RegisterScriptAfterUI(page, "SP.UI.Dialog.js", localizable: false, defer: false);
		if (returnOne)
		{
			SPPageContentManager.RegisterClientScriptBlock(page, page.GetType(), "__closeCurrentDialog_1", "var closeCurrentDialog =  function() \r\n                                                { \r\n                                                    SP.UI.ModalDialog.commonModalDialogClose(1, null); \r\n                                                } \r\n                    ExecuteOrDelayUntilScriptLoaded(closeCurrentDialog, 'sp.ui.dialog.js');");
		}
		else
		{
			SPPageContentManager.RegisterClientScriptBlock(page, page.GetType(), "__closeCurrentDialog_0", "var closeCurrentDialog =  function() \r\n                                                { \r\n                                                    SP.UI.ModalDialog.commonModalDialogClose(0, null); \r\n                                                } \r\n                    ExecuteOrDelayUntilScriptLoaded(closeCurrentDialog, 'sp.ui.dialog.js');");
		}
	}

	public SecureStoreSetCredentialsSslWarning()
	{
	}
}
