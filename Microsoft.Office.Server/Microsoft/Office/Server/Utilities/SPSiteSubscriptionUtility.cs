using System;
using System.Reflection;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Utilities;

internal static class SPSiteSubscriptionUtility
{
	private static PropertyInfo s_hasMultipleTenantInstancesProperty;

	private static PropertyInfo s_tenantInstanceIdProperty;

	internal static bool HasMultipleTenantInstances(this SPSiteSubscription siteSubscription)
	{
		if (s_hasMultipleTenantInstancesProperty == null)
		{
			Assembly assembly = Assembly.GetAssembly(typeof(SPSiteSubscription));
			s_hasMultipleTenantInstancesProperty = assembly.GetType("Microsoft.SharePoint.SPSiteSubscription").GetProperty("HasMultipleTenantInstances", BindingFlags.Instance | BindingFlags.NonPublic);
		}
		if (s_hasMultipleTenantInstancesProperty != null)
		{
			return (bool)s_hasMultipleTenantInstancesProperty.GetValue(siteSubscription, null);
		}
		return false;
	}

	internal static Guid GetTenantInstanceId(this SPSiteSubscription siteSubscription)
	{
		if (s_tenantInstanceIdProperty == null)
		{
			Assembly assembly = Assembly.GetAssembly(typeof(SPSiteSubscription));
			s_tenantInstanceIdProperty = assembly.GetType("Microsoft.SharePoint.SPSiteSubscription").GetProperty("TenantInstanceId", BindingFlags.Instance | BindingFlags.NonPublic);
		}
		if (s_tenantInstanceIdProperty != null)
		{
			return (Guid)s_tenantInstanceIdProperty.GetValue(siteSubscription, null);
		}
		return Guid.Empty;
	}
}
