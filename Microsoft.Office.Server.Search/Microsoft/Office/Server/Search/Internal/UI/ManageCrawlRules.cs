using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Internal.UI.WebControls;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ManageCrawlRules : SearchApplicationAdminPageBase
{
	protected ManageCrawlRulesControl manageCrawlRulesControl;

	protected Literal pageTitle;

	protected Literal pageHeader;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		manageCrawlRulesControl.SearchApp = base.CurrentSearchApplication;
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		string text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManageCrawlRules_PageTitle_Text), new object[1] { base.CurrentSearchApplication.Name }));
		pageTitle.Text = text;
		pageHeader.Text = text;
	}
}
