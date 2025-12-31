using System;
using System.Security.Permissions;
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
public class SearchEmail : SearchCentralAdminPageBase
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected InputFormTextBox contactEmailAddress;

	private void Page_PreRender(object sender, EventArgs e)
	{
		SearchServiceApplication currentSearchApplication = SearchApplicationAdminPageBase.GetCurrentSearchApplication(HttpContext.Current.Request, cached: false);
		if (currentSearchApplication == null)
		{
			throw new SearchApplicationNotSelectedException();
		}
		Microsoft.Office.Server.Search.Query.UserVerification.ThrowIfNotSearchAdmin(currentSearchApplication);
		pageTitle.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditSearchEmail_PageTitle_Label);
		pageHeader.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditSearchEmail_PageTitle_Label);
		if (!base.IsPostBack)
		{
			contactEmailAddress.Text = SearchService.Service.ContactEmail;
			SetFocus(contactEmailAddress);
		}
	}

	protected void OnClickOK(object sender, EventArgs e)
	{
		if (Page.IsValid)
		{
			SearchService.Service.ContactEmail = contactEmailAddress.Text;
			SearchService.Service.Update();
			if (SPContext.Current.IsPopUI)
			{
				ScriptManager.RegisterStartupScript(this, GetType(), "__OKBUTTON__", "<script type=\"text/javascript\">\r\n                     var ret ='refreshpanel()';\r\n                     window.frameElement.commonModalDialogClose(1, ret);\r\n                     </script>", addScriptTags: false);
			}
			else
			{
				SPUtility.Redirect("/searchadministration.aspx?appid=" + SearchApplicationAdminPageBase.GetCurrentSearchApplicationId(base.Request).ToString(), SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
			}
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
			SPUtility.Redirect("/searchadministration.aspx?appid=" + SearchApplicationAdminPageBase.GetCurrentSearchApplicationId(base.Request).ToString(), SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
	}
}
