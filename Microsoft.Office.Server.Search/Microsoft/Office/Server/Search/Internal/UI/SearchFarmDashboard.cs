using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SearchFarmDashboard : WebPartPage
{
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (base.IsPostBack && base.Request.QueryString["modify"] == "true")
		{
			Guid empty = Guid.Empty;
			SearchServiceApplication currentSearchApplication = SearchApplicationAdminPageBase.GetCurrentSearchApplication(HttpContext.Current.Request, cached: true);
			if (!(currentSearchApplication != null))
			{
				throw new SearchApplicationNotSelectedException();
			}
			empty = currentSearchApplication.Id;
			string url = string.Format(CultureInfo.InvariantCulture, "/_admin/search/searchconfigwizardtopologyconfig.aspx?appid={0}", new object[1] { empty.ToString() });
			SPUtility.Redirect(url, SPRedirectFlags.Static, HttpContext.Current);
		}
		else
		{
			ScriptLink.Register(Page, "spgridview.js", localizable: false);
			if (!Page.ClientScript.IsClientScriptBlockRegistered(SearchApplicationAdminPageBase.NtscScriptKey))
			{
				Page.ClientScript.RegisterClientScriptBlock(GetType(), SearchApplicationAdminPageBase.NtscScriptKey, SearchApplicationAdminPageBase.GetNtscJavaScript());
			}
		}
	}
}
