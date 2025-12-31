using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI.CentralAdmin;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class Base : Page
{
	internal const string GlobalOperationsPageUrl = "/_admin/operations.aspx";

	internal const string ServerPageUrl = "/_admin/server.aspx";

	internal virtual string PageToRedirectOnCancel => "/_admin/operations.aspx";

	public Base()
	{
		base.Error += ErrorHandler;
	}

	private void ErrorHandler(object sender, EventArgs e)
	{
		Exception lastError = base.Server.GetLastError();
		string errorMessage = ErrorUtility.ReportUnhandledPageLevelException(lastError, null);
		ErrorUtility.RedirectToStandardErrorPage(errorMessage);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		using SPGlobalAdmin sPGlobalAdmin = new SPGlobalAdmin();
		if (!sPGlobalAdmin.IsCurrentUserMachineAdmin())
		{
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException(SPResource.GetString("AdminVs401Message")));
		}
	}

	protected void OnClickCancel(object sender, EventArgs e)
	{
		SPUtility.Redirect(PageToRedirectOnCancel, SPRedirectFlags.Default, HttpContext.Current);
	}
}
