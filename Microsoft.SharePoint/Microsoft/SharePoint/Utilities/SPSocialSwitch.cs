using System;
using System.Globalization;
using System.Web.UI;
using Microsoft.SharePoint.Administration.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Utilities;

public static class SPSocialSwitch
{
	private const string IsEnabledName = "SPSocialEnabled";

	private const int CacheDuration = 5;

	private const string EnabledStateClientScriptFormat = " IsSPSocialSwitchEnabled = function() {{ return {0}; }};";

	private static readonly bool? sharedDefault = null;

	private static readonly SPAsyncCache<Guid, bool?> cache = new SPAsyncCache<Guid, bool?>("SPSocialSwitchCache", GetValue)
	{
		CacheDuration = new TimeSpan(0, 5, 0)
	};

	public static bool IsEnabled
	{
		get
		{
			if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.NewsfeedOffByDefault))
			{
				return true;
			}
			SPSiteSubscriptionIdentifier sPSiteSubscriptionIdentifier = null;
			if (SPContext.Current != null && SPContext.Current.SiteSubscription != null)
			{
				sPSiteSubscriptionIdentifier = SPContext.Current.SiteSubscription.Id;
			}
			else if (SPServiceContext.Current != null)
			{
				sPSiteSubscriptionIdentifier = SPServiceContext.Current.SiteSubscriptionId;
			}
			if (sPSiteSubscriptionIdentifier == null)
			{
				return true;
			}
			return IsEnabledOnSubscription(sPSiteSubscriptionIdentifier.Id);
		}
	}

	private static SPSiteSubscriptionSettings GetSubscriptionSettings(Guid id)
	{
		SPSiteSubscriptionIdentifier siteSubscriptionId = new SPSiteSubscriptionIdentifier(id);
		return SPSiteSubscriptionSettings.GetSettings(siteSubscriptionId);
	}

	private static bool? GetValue(Guid id)
	{
		try
		{
			SPSiteSubscriptionSettings subscriptionSettings = GetSubscriptionSettings(id);
			if (subscriptionSettings != null)
			{
				if (subscriptionSettings.TryGetProperty("SPSocialEnabled", out bool value))
				{
					return value;
				}
			}
			else
			{
				ULS.SendTraceTag(7935827u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPSocial off by default; GetValue couldn't get the site subscription settings");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7935828u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSocial off by default; GetValue failed: {0}", ex.ToString());
			bool? result = cache.PeekValue(id);
			if (result.HasValue)
			{
				return result;
			}
		}
		ULS.SendTraceTag(7935829u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPSocial off by default; Returning default value {1} for property {0}.", "SPSocialEnabled", sharedDefault);
		return sharedDefault;
	}

	public static bool IsEnabledOnSubscription(Guid subscriptionId, bool bypassCache = false)
	{
		if (bypassCache)
		{
			bool? value = GetValue(subscriptionId);
			bool result = !value.HasValue || value.Value;
			ULS.SendTraceTag(7935830u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Bypassing cache for SPSocialEnabled flag, value = {0} for subscription {1}", result.ToString(), subscriptionId.ToString());
			return result;
		}
		bool? flag = null;
		try
		{
			flag = cache.GetValue(subscriptionId, asynchronous: false);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7935831u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSocial off by default; IsEnabled failed: {0}", ex.ToString());
			return true;
		}
		if (!flag.HasValue)
		{
			bool? flag2 = YammerSwitch.IsEnabledOnSubscription(subscriptionId);
			if (flag2.HasValue && flag2 == true)
			{
				SetSPSocialSwitchState(enabled: false);
				return false;
			}
		}
		if (!flag.HasValue || !flag.HasValue)
		{
			return true;
		}
		return flag.Value;
	}

	private static void SetSPSocialSwitchState(bool enabled, SPSiteSubscription siteSubscription = null)
	{
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.NewsfeedOffByDefault))
		{
			SPSiteSubscription sPSiteSubscription = ((siteSubscription != null) ? siteSubscription : SPContext.Current.Site.SiteSubscription);
			SPSiteSubscriptionSettingsManager local = SPSiteSubscriptionSettingsManager.Local;
			SPSiteSubscriptionPropertyCollection properties = local.GetProperties(sPSiteSubscription);
			properties.SetValue("SPSocialEnabled", enabled);
			properties.Update();
			ULS.SendTraceTag(7935832u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Changing SPSocialEnabled flag to {0} for subscription {1}", enabled.ToString(), sPSiteSubscription.Id.ToString());
		}
	}

	public static bool RegisterEnabledStateClientScript(Page currentPage)
	{
		if (currentPage != null)
		{
			string script = string.Format(CultureInfo.InvariantCulture, " IsSPSocialSwitchEnabled = function() {{ return {0}; }};", new object[1] { IsEnabled ? "true" : "false" });
			SPPageContentManager.RegisterStartupScript(currentPage, typeof(SPSocialSwitch), "SPSocialSwitch.RegisterEnabledStateClientScript", script);
		}
		return IsEnabled;
	}

	public static void Enable(SPSiteSubscription siteSubscription = null)
	{
		SetSPSocialSwitchState(enabled: true, siteSubscription);
	}

	public static void Disable(SPSiteSubscription siteSubscription = null)
	{
		SetSPSocialSwitchState(enabled: false, siteSubscription);
	}
}
