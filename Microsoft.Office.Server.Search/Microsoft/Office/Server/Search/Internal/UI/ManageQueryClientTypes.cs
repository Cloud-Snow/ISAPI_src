using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Internal.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ManageQueryClientTypes : SearchAdminPageBase
{
	protected PageLevelError pageLevelError;

	protected Literal pageTitle;

	protected Literal pageHeader;

	protected ManageQueryClientTypesControl manageQueryClientTypesControl;

	protected override void OnInit(EventArgs eventArgs)
	{
		base.OnInit(eventArgs);
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(Page.Request, "request");
		string value = Page.Request["level"];
		if (!Enum.TryParse<SearchObjectLevel>(value, ignoreCase: true, out var result) || result != SearchObjectLevel.SPSiteSubscription)
		{
			ErrorUtility.RedirectToStandardErrorPage(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IncorrectSearchObjectLevel), new object[1] { string.Empty }));
		}
		else
		{
			manageQueryClientTypesControl.Owner = new SearchObjectOwner(result);
			manageQueryClientTypesControl.SearchApp = (SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current);
			manageQueryClientTypesControl.EditPage = "EditQueryClientTypes.aspx";
		}
	}

	protected override void OnLoad(EventArgs eventArgs)
	{
		base.OnLoad(eventArgs);
		pageTitle.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageQueryClientTypes_PageTitle_Text));
		pageHeader.Text = pageTitle.Text;
	}
}
