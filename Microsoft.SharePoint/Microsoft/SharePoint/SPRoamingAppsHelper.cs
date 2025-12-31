namespace Microsoft.SharePoint;

internal static class SPRoamingAppsHelper
{
	internal const string RoamingAppsEnabledPropertyName = "RoamApps";

	public static bool IsRoamingAppsEnabledOnSiteSubscription(SPSiteSubscription subscription)
	{
		bool result = true;
		if (subscription != null && SPSiteSubscriptionPropertyHelper.GetSiteSubscriptionProperty(subscription, "RoamApps", out bool propertyValue))
		{
			result = propertyValue;
		}
		return result;
	}

	public static void SetRoamingAppsEnabledOnSiteSubscription(SPSiteSubscription siteSubscription, bool roamingAppsEnabled)
	{
		SPSiteSubscriptionPropertyHelper.SetSiteSubscriptionProperty(siteSubscription, "RoamApps", roamingAppsEnabled);
	}
}
