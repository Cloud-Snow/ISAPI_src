using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Packaging;

internal static class DatabaseProviderSettings
{
	private static readonly ULSCatBase ULSCategory = ULSCat.msoulscat_WSS_AppDeployment;

	public static bool IsEnabled(SPSiteSubscription siteSubscription)
	{
		bool flag;
		if (siteSubscription != null)
		{
			flag = SPTenantAdmin.CheckTenantIsAccessOn(siteSubscription);
			ULS.SendTraceTag(4485153u, ULSCategory, ULSTraceLevel.Medium, "DatabaseProviderSettings.IsEnabled = '{0}'", flag);
		}
		else
		{
			flag = true;
			ULS.SendTraceTag(4485154u, ULSCategory, ULSTraceLevel.Medium, "DatabaseProviderSettings.IsEnabled = '{0}'. Choosing default value since sitesubscription is null", flag);
		}
		return flag;
	}
}
