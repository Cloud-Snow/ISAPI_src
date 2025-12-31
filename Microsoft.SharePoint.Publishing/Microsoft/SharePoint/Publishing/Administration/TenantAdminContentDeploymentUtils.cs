using System;
using System.Globalization;

namespace Microsoft.SharePoint.Publishing.Administration;

internal static class TenantAdminContentDeploymentUtils
{
	private const string EnabledForContentDeploymentKey = "EnabledForCD";

	internal const string Separator = ";";

	internal static readonly Guid TenantAdminLinksFeatureGuid = new Guid("98311581-29C5-40E8-9347-BD5732F0CB3E");

	internal static bool IsContentDeploymentEnabled(ContentDeploymentPath path)
	{
		bool result = false;
		if (path != null && !string.IsNullOrEmpty(path.SourceSiteUrl))
		{
			using SPSite site = new SPSite(path.SourceSiteUrl);
			SPServiceContext context = SPServiceContext.GetContext(site);
			result = IsContentDeploymentEnabledForSite(site, GetSitesWithEnabledContentDeployment(context));
		}
		return result;
	}

	internal static void SetSitesWithEnabledContentDeployment(SPSiteSubscription subscription, string sites)
	{
		if (subscription == null)
		{
			return;
		}
		SPSiteSubscriptionSettingsManager local = SPSiteSubscriptionSettingsManager.Local;
		if (local != null)
		{
			if (sites == null)
			{
				sites = string.Empty;
			}
			SPSiteSubscriptionPropertyCollection properties = local.GetProperties(subscription);
			properties.SetValue("EnabledForCD", sites);
			properties.Update();
		}
	}

	internal static string GetSitesWithEnabledContentDeployment(SPServiceContext serviceContext)
	{
		string value = string.Empty;
		if (serviceContext != null && serviceContext.SiteSubscriptionId != Guid.Empty)
		{
			SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(serviceContext);
			if (settings.TryGetProperty("EnabledForCD", out value))
			{
				if (value == null)
				{
					value = string.Empty;
				}
			}
			else
			{
				value = string.Empty;
			}
		}
		return value;
	}

	internal static bool IsContentDeploymentEnabledForSite(SPSite site, string sites)
	{
		if (site != null && sites != null)
		{
			return sites.Contains(GetSiteId(site));
		}
		return false;
	}

	internal static string GetSiteId(SPSite site)
	{
		if (site == null)
		{
			return string.Empty;
		}
		return site.ID.ToString("D", CultureInfo.InvariantCulture);
	}
}
