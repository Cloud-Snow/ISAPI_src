using System;
using System.Globalization;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.TenantSecureStoreAdministration;

public class SSSAdminBasePage : LayoutsPageBase
{
	private SecureStoreServiceApplicationProxy currentProxy;

	protected SecureStoreServiceApplicationProxy CurrentProxy
	{
		get
		{
			if (currentProxy == null)
			{
				SPServiceContext current = SPServiceContext.Current;
				if (current == null)
				{
					ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "No default SPServiceContext found.");
					throw new InvalidOperationException();
				}
				currentProxy = current.GetDefaultProxy(typeof(SecureStoreServiceApplicationProxy)) as SecureStoreServiceApplicationProxy;
				if (null == currentProxy)
				{
					throw new SPException(Resources.ResourceManager.GetString("SSSAdmin_DefaultProxyNotFound", CultureInfo.CurrentUICulture));
				}
				if (SPServiceApplicationProxyUtilities.GetPartitionOptions(currentProxy) == SPPartitionOptions.UnPartitioned)
				{
					currentProxy = null;
					throw new SPException(Resources.ResourceManager.GetString("SSSAdmin_ServiceAppNotPartitioned", CultureInfo.CurrentUICulture));
				}
			}
			return currentProxy;
		}
	}

	protected string DefaultControlName { get; set; }

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		SPContext current = SPContext.Current;
		if (current == null)
		{
			throw new InvalidOperationException();
		}
		if (current.SiteSubscription == null)
		{
			throw new SPException(Resources.ResourceManager.GetString("SSSAdmin_TenantAdminNoSiteSubscription", CultureInfo.CurrentUICulture));
		}
		if (SPAdministrationSiteType.TenantAdministration != current.Site.AdministrationSiteType)
		{
			throw new SPException(Resources.ResourceManager.GetString("SSSAdmin_NonTenantAdministrationSite", CultureInfo.CurrentUICulture));
		}
		SPFeature sPFeature = SPContext.Current.Web.Features[new Guid("B738400A-F08A-443d-96FA-A852D0356BBA")];
		if (sPFeature == null)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Secure Store Tenant admin feature is not enabled.");
			throw new SPException(Resources.ResourceManager.GetString("SSSAdmin_TenantAdminFeatureNotActivated", CultureInfo.CurrentUICulture));
		}
		LobiServerUtils.RegisterPageDefaultControl(this, GetType(), DefaultControlName);
	}

	public SSSAdminBasePage()
	{
	}
}
