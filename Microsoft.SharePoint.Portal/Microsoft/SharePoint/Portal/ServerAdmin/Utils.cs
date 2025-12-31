using System.Web;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.ServerAdmin;

internal static class Utils
{
	internal static void CheckUserRight(HttpContext context)
	{
		if (!IsAdminUser())
		{
			SPUtility.Redirect("AccessDeniedError.aspx", SPRedirectFlags.Default, context);
		}
	}

	private static bool IsAdminUser()
	{
		using SPGlobalAdmin sPGlobalAdmin = new SPGlobalAdmin();
		return sPGlobalAdmin.IsCurrentUserGlobalAdmin() || sPGlobalAdmin.IsCurrentUserMachineAdmin();
	}
}
