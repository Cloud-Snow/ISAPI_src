using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Internal.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class EditCrawlRule : SearchApplicationAdminPageBase
{
	protected PageLevelError pageLevelWarning;

	protected EditCrawlRuleControl editCrawlRuleControl;

	protected Literal pageTitle;

	protected Literal pageHeader;

	protected PageLevelError pageLevelError;

	protected Button BtnOkBottom;

	protected Button BtnCancelBottom;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		editCrawlRuleControl.SearchApp = base.CurrentSearchApplication;
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		string value = base.Request.QueryString["path"];
		if (string.IsNullOrEmpty(value))
		{
			string text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditCrawlRule_AddPageTitle_Text), new object[1] { base.CurrentSearchApplication.Name }));
			pageTitle.Text = text;
			pageHeader.Text = text;
		}
		else
		{
			string text2 = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditCrawlRule_PageTitle_Text), new object[1] { base.CurrentSearchApplication.Name }));
			pageTitle.Text = text2;
			pageHeader.Text = text2;
		}
		if (StringSupport.StringCompareInvariantCulture(SPAlternateUrl.ContextUri.Scheme, "https", ignoreCase: true) != 0)
		{
			pageLevelWarning.ErrorText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SvrAdminGeneral_SSL_Not_Used_Warning);
		}
	}

	protected void BtnOk_Click(object sender, EventArgs args)
	{
		editCrawlRuleControl.Commit();
		if (base.IsValid)
		{
			SPUtility.Redirect(FormatPageUrlWithSSAId("managecrawlrules.aspx?start=" + editCrawlRuleControl.StartAt), SPRedirectFlags.Static, HttpContext.Current);
		}
	}

	protected void BtnCancel_Click(object sender, EventArgs args)
	{
		SPUtility.Redirect(FormatPageUrlWithSSAId("managecrawlrules.aspx"), SPRedirectFlags.Static, HttpContext.Current);
	}
}
