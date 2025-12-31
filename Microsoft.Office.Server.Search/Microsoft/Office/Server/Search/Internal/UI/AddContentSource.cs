using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Internal.UI.WebControls;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class AddContentSource : SearchApplicationAdminPageBase
{
	protected AddContentSourceControl addContentSourceControl;

	protected Literal pageTitle;

	protected Literal pageHeader;

	protected Button BtnOkBottom;

	protected Button BtnCancelBottom;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		addContentSourceControl.SearchApp = base.CurrentSearchApplication;
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		string text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_PageTitle_Text), new object[1] { base.CurrentSearchApplication.Name }));
		pageTitle.Text = text;
		pageHeader.Text = text;
	}

	protected void BtnOk_Click(object sender, EventArgs args)
	{
		addContentSourceControl.Commit();
		if (base.IsValid)
		{
			SPUtility.Redirect(FormatPageUrlWithSSAId("ListContentSources.aspx"), SPRedirectFlags.Static, HttpContext.Current);
		}
	}

	protected void BtnCancel_Click(object sender, EventArgs args)
	{
		SPUtility.Redirect(FormatPageUrlWithSSAId("ListContentSources.aspx"), SPRedirectFlags.Static, HttpContext.Current);
	}
}
