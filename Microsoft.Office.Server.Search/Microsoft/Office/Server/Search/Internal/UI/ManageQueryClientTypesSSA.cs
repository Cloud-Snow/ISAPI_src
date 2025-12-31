using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Internal.UI.WebControls;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ManageQueryClientTypesSSA : SearchApplicationAdminPageBase
{
	protected PageLevelError pageLevelError;

	protected Literal pageTitle;

	protected Literal pageHeader;

	protected ManageQueryClientTypesControl manageQueryClientTypesControl;

	protected override void OnInit(EventArgs eventArgs)
	{
		base.OnInit(eventArgs);
		manageQueryClientTypesControl.Owner = new SearchObjectOwner(SearchObjectLevel.Ssa);
		manageQueryClientTypesControl.SearchApp = base.CurrentSearchApplication;
		manageQueryClientTypesControl.EditPage = FormatPageUrlWithSSAId("EditQueryClientTypesSSA.aspx");
	}

	protected override void OnLoad(EventArgs eventArgs)
	{
		base.OnLoad(eventArgs);
		pageTitle.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageQueryClientTypes_PageTitle_Text_SSA), new object[1] { base.CurrentSearchApplication.Name }));
		pageHeader.Text = pageTitle.Text;
	}
}
