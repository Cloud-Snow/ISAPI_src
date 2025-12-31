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
public class EditQueryClientTypesSSA : SearchApplicationAdminPageBase
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected PageLevelError pageLevelWarning;

	protected EditQueryClientTypesControl editQueryClientTypesControl;

	protected override void OnInit(EventArgs eventArgs)
	{
		base.OnInit(eventArgs);
		editQueryClientTypesControl.Owner = new SearchObjectOwner(SearchObjectLevel.Ssa);
		editQueryClientTypesControl.SearchApp = base.CurrentSearchApplication;
	}

	protected override void OnLoad(EventArgs eventArgs)
	{
		base.OnLoad(eventArgs);
		pageTitle.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditQueryClientTypes_PageTitle_Text_SSA), new object[1] { base.CurrentSearchApplication.Name }));
		pageHeader.Text = pageTitle.Text;
	}
}
