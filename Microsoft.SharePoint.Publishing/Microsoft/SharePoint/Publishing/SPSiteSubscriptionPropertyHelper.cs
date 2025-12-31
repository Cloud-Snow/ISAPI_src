using System;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.SharePoint.Publishing;

internal static class SPSiteSubscriptionPropertyHelper
{
	public static bool GetSiteSubscriptionProperty(SPSiteSubscription siteSubscription, string propertyName, out bool propertyValue)
	{
		propertyValue = false;
		if (siteSubscription != null)
		{
			SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(siteSubscription);
			if (settings != null)
			{
				if (settings.TryGetProperty(propertyName, out propertyValue))
				{
					return true;
				}
				return false;
			}
			LogErrorMessage(string.Format(CultureInfo.InvariantCulture, "Error while retrieving property {0} from site subscription {1}. Site subscription settings not found.", new object[2] { propertyName, siteSubscription.Id }));
		}
		else
		{
			LogErrorMessage("Site subscription for the current tenant does not exist.");
		}
		return false;
	}

	public static void SetSiteSubscriptionProperty(SPSiteSubscription siteSubscription, string propertyName, bool propertyValue)
	{
		if (siteSubscription != null)
		{
			SPSiteSubscriptionSettingsManager local = SPSiteSubscriptionSettingsManager.Local;
			if (local != null)
			{
				SPSiteSubscriptionPropertyCollection properties = local.GetProperties(siteSubscription);
				properties.SetValue(propertyName, propertyValue);
				properties.Update();
			}
			else
			{
				LogErrorMessage("Site subscription settings manager is not available.");
			}
		}
		else
		{
			LogErrorMessage("Site subscription for the current tenant does not exist.");
		}
	}

	public static bool GetSiteSubscriptionProperty(SPSiteSubscription siteSubscription, string propertyName, out string propertyValue)
	{
		propertyValue = null;
		if (siteSubscription != null)
		{
			SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(siteSubscription);
			if (settings != null)
			{
				if (settings.TryGetProperty(propertyName, out propertyValue))
				{
					return true;
				}
				return false;
			}
			LogErrorMessage(string.Format(CultureInfo.InvariantCulture, "Error while retrieving property {0} from site subscription {1}. Site subscription settings not found.", new object[2] { propertyName, siteSubscription.Id }));
		}
		else
		{
			LogErrorMessage("Site subscription for the current tenant does not exist.");
		}
		return false;
	}

	public static void SetSiteSubscriptionPropertyOrThrow(SPSiteSubscription siteSubscription, string propertyName, string propertyValue)
	{
		if (siteSubscription == null)
		{
			throw new ArgumentNullException("siteSubscription");
		}
		SPSiteSubscriptionSettingsManager local = SPSiteSubscriptionSettingsManager.Local;
		if (local == null)
		{
			throw new InvalidOperationException("Site subscription settings manager is not available.");
		}
		SPSiteSubscriptionPropertyCollection properties = local.GetProperties(siteSubscription);
		properties.SetValue(propertyName, propertyValue);
		properties.Update();
	}

	private static void LogErrorMessage(string message)
	{
		ULS.SendTraceTag(4764053u, ULSCat.msoulscat_SPS_Administration, ULSTraceLevel.Unexpected, message);
	}
}
