using System;
using System.Globalization;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

internal static class SPSecurityTokenServiceDiscoveryManager
{
	private const string AuthenticationRealmKey = "MS.SP.AuthRealm";

	internal static SPSecurityTokenServiceConnectionInformation DiscoverApplicationSecurityTokenService(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		SPSecurityTokenServiceConnectionInformation connectionInformation = null;
		if (!TryDiscoverApplicationSecurityTokenService(serviceContext, out connectionInformation))
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "AzureAccessControlServiceIsUnavailable"));
		}
		return connectionInformation;
	}

	internal static bool TryDiscoverApplicationSecurityTokenService(SPServiceContext serviceContext, out SPSecurityTokenServiceConnectionInformation connectionInformation)
	{
		return TryDiscoverApplicationSecurityTokenService(serviceContext, null, out connectionInformation);
	}

	internal static bool TryDiscoverApplicationSecurityTokenService(SPServiceContext serviceContext, SPIdentityContext identityContext, out SPSecurityTokenServiceConnectionInformation connectionInformation)
	{
		if (null == serviceContext)
		{
			ULS.SendTraceTag(7628559u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Unexpected, "ServiceContext is null.");
			throw new ArgumentNullException("serviceContext");
		}
		string text = null;
		if (identityContext != null && identityContext.IsSystemTenant)
		{
			ULS.SendTraceTag(7628560u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Medium, "Current SPIdentity is SystemTenant Identity: {0}.", identityContext.IsSystemTenant);
			text = SPFarm.LocalOrThrow.SystemTenantRealm;
			ULS.SendTraceTag(7628561u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Medium, "Can retrieve system tenant realm for context: '{0}'. value: '{1}'", null != text, text);
		}
		else
		{
			text = AuthenticationRealmForContext(serviceContext);
		}
		bool flag = false;
		connectionInformation = null;
		ISecurityTokenServiceDiscoveryProvider discoveryProvider = SPAzureAccessControlServiceApplicationProxy.GetDiscoveryProvider(serviceContext);
		if (discoveryProvider != null)
		{
			connectionInformation = discoveryProvider.DiscoverSecurityTokenService(text);
		}
		return null != connectionInformation;
	}

	internal static string AuthenticationRealmForContext(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		ULS.SendTraceTag(840154u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "Retrieving the authentication realm for context '{0}'.", serviceContext.SiteSubscriptionId.ToString());
		string text = null;
		text = ((!(SPSiteSubscriptionIdentifier.Default != serviceContext.SiteSubscriptionId)) ? SPFarm.LocalOrThrow.AuthenticationRealm : GetAuthenticationRealmForSiteSubscription(serviceContext));
		if (!string.IsNullOrEmpty(text))
		{
			ULS.SendTraceTag(840155u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "Retrieved the authentication realm for context '{0}' as '{1}'.", serviceContext.SiteSubscriptionId.ToString(), text);
		}
		else
		{
			ULS.SendTraceTag(902735u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "The authentication realm for '{0}' could not be retrieved.", serviceContext.SiteSubscriptionId.ToString());
		}
		return text;
	}

	internal static void SetAuthenticationRealmForContext(SPServiceContext serviceContext, string realm)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		if (SPSiteSubscriptionIdentifier.Default != serviceContext.SiteSubscriptionId)
		{
			SetAuthenticationRealmForSiteSubscription(serviceContext.SiteSubscriptionId, realm);
			return;
		}
		SPFarm localOrThrow = SPFarm.LocalOrThrow;
		localOrThrow.AuthenticationRealm = realm;
		localOrThrow.Update();
	}

	private static string GetAuthenticationRealmForSiteSubscription(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		string value = null;
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(serviceContext);
		if (settings == null)
		{
			throw new InvalidOperationException();
		}
		settings.TryGetAdminProperty("MS.SP.AuthRealm", out value);
		if (string.IsNullOrEmpty(value))
		{
			value = serviceContext.SiteSubscriptionId.ToString();
		}
		return value;
	}

	private static void SetAuthenticationRealmForSiteSubscription(SPSiteSubscriptionIdentifier siteSubscriptionIdentifier, string realm)
	{
		if (SPSiteSubscriptionIdentifier.Default == siteSubscriptionIdentifier)
		{
			throw new ArgumentOutOfRangeException("siteSubscriptionIdentifier");
		}
		SPSiteSubscriptionSettingsManager localOrThrow = SPSiteSubscriptionSettingsManager.LocalOrThrow;
		SPSiteSubscription sPSiteSubscription = SPFarm.LocalOrThrow.SiteSubscriptions[siteSubscriptionIdentifier];
		if (sPSiteSubscription == null)
		{
			throw new ArgumentOutOfRangeException("siteSubscriptionIdentifier");
		}
		SPSiteSubscriptionPropertyCollection adminProperties = localOrThrow.GetAdminProperties(sPSiteSubscription);
		if (adminProperties == null)
		{
			throw new InvalidOperationException();
		}
		realm = SPUtility.ConvertToLowercasePrintableASCII(CultureInfo.CurrentUICulture, realm);
		adminProperties.SetValue("MS.SP.AuthRealm", realm);
		adminProperties.Update();
	}
}
