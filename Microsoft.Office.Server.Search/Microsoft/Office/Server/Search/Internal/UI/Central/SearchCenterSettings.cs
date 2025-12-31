using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI.Central;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SearchCenterSettings : SearchApplicationAdminPageBase
{
	protected InputFormTextBox TextBoxUrl;

	protected Button ButtonCancel;

	protected Button ButtonSave;

	protected override void OnInit(EventArgs e)
	{
		if (!(SPContext.Current.Site.WebApplication is SPAdministrationWebApplication))
		{
			ULS.SendTraceTag(1922388u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Site is not central admin.");
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(base.CurrentSearchApplication, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
	}

	protected override void OnLoad(EventArgs e)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(TextBoxUrl, "TextBoxUrl");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(ButtonCancel, "ButtonCancel");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(ButtonSave, "ButtonSave");
		CssRegistration.Register("Themable/layouts.css");
		if (base.IsPostBack)
		{
			SPUtility.ValidateFormDigest();
		}
		else if (base.CurrentSearchApplication != null)
		{
			TextBoxUrl.Text = base.CurrentSearchApplication.SearchCenterUrl;
		}
		SetFocus(TextBoxUrl);
		base.OnLoad(e);
	}

	protected void ButtonSave_Click(object sender, EventArgs e)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(base.CurrentSearchApplication, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		string text = TextBoxUrl.Text;
		if (base.CurrentSearchApplication != null && text != null)
		{
			text = text.Trim().TrimEnd('/');
			base.CurrentSearchApplication.SearchCenterUrl = text;
			base.CurrentSearchApplication.Update();
		}
		if (SPContext.Current.IsPopUI)
		{
			ScriptManager.RegisterStartupScript(this, GetType(), "__OKBUTTON__", "<script type=\"text/javascript\">\r\n                     var ret ='refreshpanel()';\r\n                     window.frameElement.commonModalDialogClose(1, ret);\r\n                     </script>", addScriptTags: false);
		}
		else
		{
			Redirect();
		}
	}

	protected void ButtonCancel_Click(object sender, EventArgs e)
	{
		if (SPContext.Current.IsPopUI)
		{
			ScriptManager.RegisterStartupScript(this, GetType(), "__CANCELBUTTON__", "<script type=\"text/javascript\">\r\n                     if(null!=window.frameElement) window.frameElement.cancelPopUp();\r\n                     </script>", addScriptTags: false);
		}
		else
		{
			Redirect();
		}
	}

	private void Redirect()
	{
		SPUtility.Redirect(FormatPageUrlWithSSAId("/searchadministration.aspx"), SPRedirectFlags.Static, HttpContext.Current);
	}
}
