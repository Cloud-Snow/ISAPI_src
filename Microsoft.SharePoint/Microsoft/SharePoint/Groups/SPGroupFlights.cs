using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Groups;

public static class SPGroupFlights
{
	internal static bool DynamicClaimsFeatureEnabled => FeatureEnabledOnGlobalSnapshot(ExpFeatureId.DynamicClaims);

	internal static bool FederatedDirectoryClaimProviderFeatureEnabled => FeatureEnabledOnGlobalSnapshot(ExpFeatureId.FederatedDirectoryClaimProvider);

	internal static bool FederatedDirectoryPersistedCacheEnabled => FeatureEnabledOnGlobalSnapshot(ExpFeatureId.UseFdPersistedCache, logAsNewCode: true);

	public static bool SPContextPreCheckInAdapterFeatureEnabled => FeatureEnabledOnGlobalSnapshot(ExpFeatureId.SPContextPreCheckInAdapter);

	internal static bool UseFastSiteCreationForGroupsFeatureEnabled => FeatureEnabledOnGlobalSnapshot(ExpFeatureId.UseFSCForGroups);

	internal static bool DynamicAugmentationEnabledForUser(string logOn)
	{
		if (!DynamicClaimsFeatureEnabled)
		{
			ULS.SendTraceTag(6169889u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "DynamicAugmentationEnabledForUser: The DynamicClaims flighting flag is not enabled. Returning false. LogOn: {0}", logOn);
			return false;
		}
		return IsExpFeatureEnabledForUser(ExpFeatureId.JustInTimeAugmentation, logOn);
	}

	internal static bool PrefetchEnabledForUser(string logOn)
	{
		return IsExpFeatureEnabledForUser(ExpFeatureId.PrefetchUserAtLogOn, logOn, logAsNewCode: true);
	}

	public static bool IsExpFeatureEnabledForUser(ExpFeatureId featureId, string userIdentifier, bool logAsNewCode = false)
	{
		bool flag = false;
		if (string.IsNullOrEmpty(userIdentifier))
		{
			flag = false;
			ULS.SendTraceTag(7098373u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "IsFeatureEnabledForUser received a null or empty user identifier. Returning false. Feature: '{0}' User: '{1}'.", featureId.ToString(), userIdentifier ?? "Null");
		}
		else
		{
			using (new SPMonitoredScope("Microsoft.SharePoint.Groups.SPGroupFlights.IsExpFeatureEnabledForUser: Flighting check.", TraceSeverity.Verbose))
			{
				try
				{
					KeyValuePair<string, string> keyValuePair = new KeyValuePair<string, string>("user", userIdentifier);
					VariantConfigurationSnapshot newSnapshot = VariantConfiguration.GetNewSnapshot(keyValuePair);
					IExpFeatureToggle expFeature = newSnapshot.GetExpFeature<IExpFeatureToggle>(featureId, new KeyValuePair<string, string>[0]);
					flag = expFeature.Enabled;
					ULS.SendTraceTag(7098374u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "IsExpFeatureEnabledForUser checked flight status for a user. Feature: '{0}' User: '{1}' Enabled: '{2}'.", featureId.ToString(), userIdentifier, flag.ToString(CultureInfo.InvariantCulture));
					if (logAsNewCode && flag)
					{
						ULS.SendTraceTag(7098375u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "=== NEW CODE EXECUTING IN THIS REQUEST. Feature: '{0}' User: '{1}'.", featureId.ToString(), userIdentifier);
					}
				}
				catch (Exception ex)
				{
					flag = false;
					ULS.SendTraceTag(7098376u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "IsExpFeatureEnabledForUser caught an exception checking flight status for a user. Feature: '{0}' User: '{1}' Exception: '{2}'.", featureId.ToString(), userIdentifier, ex.ToString());
				}
			}
		}
		return flag;
	}

	internal static bool IsExpFeatureEnabledForSubscription(ExpFeatureId featureId, SPSiteSubscription subscription, bool logAsNewCode = false)
	{
		bool flag = false;
		if (subscription == null)
		{
			flag = false;
			ULS.SendTraceTag(8201729u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "IsFeatureEnabledForSubscription received a null or empty Subscription. Returning false. Feature: '{0}'.", featureId.ToString());
		}
		else
		{
			using (new SPMonitoredScope("Microsoft.SharePoint.Groups.SPGroupFlights.IsExpFeatureEnabledForSubscription: Flighting check.", TraceSeverity.Verbose))
			{
				try
				{
					KeyValuePair<string, string> keyValuePair = new KeyValuePair<string, string>("tenant", subscription.Id.ToString());
					VariantConfigurationSnapshot newSnapshot = VariantConfiguration.GetNewSnapshot(keyValuePair);
					IExpFeatureToggle expFeature = newSnapshot.GetExpFeature<IExpFeatureToggle>(featureId, new KeyValuePair<string, string>[0]);
					flag = expFeature.Enabled;
					ULS.SendTraceTag(8201730u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "IsExpFeatureEnabledForSubscription checked flight status for a Subscription. Feature: '{0}', Subscription: '{1}', Enabled: '{2}'.", featureId.ToString(), subscription.Id.ToString(), flag.ToString(CultureInfo.InvariantCulture));
					if (logAsNewCode && flag)
					{
						ULS.SendTraceTag(8201731u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "=== NEW CODE EXECUTING IN THIS SUBSCRIPTION. Feature: '{0}', Subscription: '{1}'.", featureId.ToString(), subscription.Id.ToString());
					}
				}
				catch (Exception ex)
				{
					flag = false;
					ULS.SendTraceTag(8201732u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "IsExpFeatureEnabledForSubscription caught an exception checking flight status for Subscription. Feature: '{0}' Subscription: '{1}' Exception: '{2}'.", featureId.ToString(), subscription.Id.ToString(), ex.ToString());
				}
			}
		}
		return flag;
	}

	private static bool FeatureEnabledOnGlobalSnapshot(ExpFeatureId featureId, bool logAsNewCode = false)
	{
		bool flag = false;
		using (new SPMonitoredScope("Microsoft.SharePoint.Groups.SPGroupFlights.FeatureEnabledOnGlobalSnapshot: Flighting check.", TraceSeverity.Verbose))
		{
			flag = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(featureId);
		}
		ULS.SendTraceTag(6169890u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "FeatureEnabledOnGlobalSnapshot checked a flighting flag on the global snapshot. Feature: {0} Enabled: {1}", featureId.ToString(), flag);
		if (logAsNewCode && flag)
		{
			ULS.SendTraceTag(6169891u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "=== NEW CODE EXECUTING IN THIS REQUEST. Feature: {0}", featureId.ToString());
		}
		return flag;
	}
}
