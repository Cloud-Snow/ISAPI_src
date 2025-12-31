using System;
using System.Collections.Generic;
using System.Threading;
using Microsoft.IdentityModel.Claims;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Discovery.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;

namespace Microsoft.Office.Server.Utilities;

public sealed class ExchangeUtility
{
	public const string UserAgent_EDiscovery = "EDiscovery";

	public const string UserAgent_PhotoImport = "PhotoImport";

	public const string UserAgent_SendMailExtensionControl = "SendMailExtensionControl";

	public const string UserAgent_SiteMailboxPolicy = "SiteMailboxPolicy";

	public const string UserAgent_SiteMailboxApp = "SiteMailboxApp";

	internal const string ExchangeAutodiscoverDomainProperty = "ExchangeAutodiscoverDomain";

	internal const string RealmProperty = "OAuthRealm";

	private const string ExchangeAutodiscoverDomainFallbackPrefix = "autodiscover.";

	private ExchangeUtility()
	{
	}

	public static string GetAutodiscoverDomain(SPServiceContext context, SPWebApplication webApplication)
	{
		return GetAutodiscoverDomain(context, webApplication, null);
	}

	public static string GetAutodiscoverDomain(SPServiceContext context, SPWebApplication webApplication, string fallbackDomain)
	{
		return GetAutodiscoverDomain(context, webApplication, fallbackDomain, null);
	}

	public static string GetAutodiscoverDomain(SPServiceContext context, SPWebApplication webApplication, string fallbackDomain, string userEmail)
	{
		string configuredProperty = GetConfiguredProperty(context, webApplication, "ExchangeAutodiscoverDomain");
		if (string.IsNullOrEmpty(configuredProperty) && !string.IsNullOrEmpty(fallbackDomain))
		{
			ULS.SendTraceTag(2188737u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.VerboseEx, "GetAutodiscoverDomain: Returning fallback Domain: {0}", fallbackDomain);
			return fallbackDomain;
		}
		ULS.SendTraceTag(2188738u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.VerboseEx, "GetAutodiscoverDomain: Returning Domain: {0}", configuredProperty);
		return configuredProperty;
	}

	public static string GetRealm(SPServiceContext context, SPWebApplication webApplication = null, string userEmail = "")
	{
		string text = GetConfiguredProperty(context, webApplication, "OAuthRealm");
		if (string.IsNullOrEmpty(text))
		{
			text = ((!string.IsNullOrEmpty(userEmail)) ? GetRealmFromEmail(userEmail) : GetRealmFromEmail(GetUserEmail()));
		}
		return text;
	}

	private static string GetConfiguredProperty(SPServiceContext context, SPWebApplication webApplication, string propertyKey)
	{
		if (context == null)
		{
			ULS.SendTraceTag(2188739u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.VerboseEx, "GetConfiguredProperty: Null Service Context");
			return null;
		}
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(context);
		string value;
		if (settings != null && context.SiteSubscriptionId != Guid.Empty)
		{
			settings.TryGetProperty(propertyKey, out value);
			if (!string.IsNullOrEmpty(value))
			{
				ULS.SendTraceTag(2188740u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.VerboseEx, "GetConfiguredProperty: Returning Site Subscription Property Key: {0} Value: {1}", propertyKey, value);
				return value;
			}
		}
		if (webApplication == null)
		{
			ULS.SendTraceTag(2188741u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.VerboseEx, "GetConfiguredProperty: Null Web Application");
			return null;
		}
		value = webApplication.Properties[propertyKey] as string;
		if (!string.IsNullOrEmpty(value))
		{
			ULS.SendTraceTag(2188742u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.VerboseEx, "GetConfiguredProperty: Returning Web Application Property Key: {0} Value: {1}", propertyKey, value);
			return value;
		}
		ULS.SendTraceTag(2188743u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.VerboseEx, "GetConfiguredProperty: No Property Configured for {0}; returning null", propertyKey);
		return null;
	}

	public static string GetRealmFromEmail(string upn)
	{
		char[] separator = new char[1] { '@' };
		if (string.IsNullOrEmpty(upn))
		{
			return null;
		}
		string[] array = upn.Split(separator);
		if (array.Length == 2)
		{
			return array[1];
		}
		return null;
	}

	public static void GetPhotoUrls(SPWebApplication webApp, string email, out Uri photosUri, out Uri ecpPhotoUri, out string onlineUser, string userAgent = "")
	{
		photosUri = null;
		ecpPhotoUri = null;
		onlineUser = null;
		AutodiscoverResponse autodiscoverResponse = Autodiscover(new AutodiscoverSetting[3]
		{
			AutodiscoverSetting.PhotosUrl,
			AutodiscoverSetting.EcpPhotoUrl,
			AutodiscoverSetting.UserMSOnline
		}, email, webApp, userAgent);
		if (autodiscoverResponse.Error == AutodiscoverError.NoError)
		{
			photosUri = autodiscoverResponse.Urls[AutodiscoverSetting.PhotosUrl];
			ecpPhotoUri = autodiscoverResponse.Urls[AutodiscoverSetting.EcpPhotoUrl];
			Uri uri = autodiscoverResponse.Urls[AutodiscoverSetting.UserMSOnline];
			if (uri != null)
			{
				onlineUser = uri.ToString();
			}
		}
	}

	public static Uri GetEwsUrl(SPWebApplication webApp, string email, string userAgent = "")
	{
		ExchangeSettings exchangeSettings = GetExchangeSettings(SPServiceContext.Current, webApp, userAgent);
		exchangeSettings.UserEmail = email;
		return GetEwsUrl(exchangeSettings);
	}

	public static Uri GetEwsUrl(ExchangeSettings exchangeSettings)
	{
		if (exchangeSettings == null)
		{
			return null;
		}
		AutodiscoverResponse autodiscoverResponse = Autodiscover(new AutodiscoverSetting[1] { AutodiscoverSetting.ExchangeWebServicesUrl }, exchangeSettings.UserEmail, exchangeSettings);
		if (autodiscoverResponse.Error == AutodiscoverError.NoError)
		{
			return autodiscoverResponse.Urls[AutodiscoverSetting.ExchangeWebServicesUrl];
		}
		return null;
	}

	public static Uri GetEwsUrl(SPWebApplication webApp)
	{
		return GetEwsUrl(webApp, GetUserEmail());
	}

	public static string GetUserEmail()
	{
		if (!(Thread.CurrentPrincipal.Identity is IClaimsIdentity { IsAuthenticated: not false } claimsIdentity))
		{
			return null;
		}
		return GetUserEmail(claimsIdentity.Claims, null);
	}

	public static string GetUserEmail(IEnumerable<Claim> claims, string currentUserEmail)
	{
		string text = string.Empty;
		string result = string.Empty;
		if (claims != null)
		{
			foreach (Claim claim in claims)
			{
				if (SPClaimTypes.Equals(SPClaimTypes.SMTP, claim.ClaimType))
				{
					text = claim.Value;
					break;
				}
				if (SPClaimTypes.Equals(SPClaimTypes.UserPrincipalName, claim.ClaimType))
				{
					result = claim.Value;
					if (!string.IsNullOrEmpty(text))
					{
						break;
					}
				}
			}
		}
		if (!string.IsNullOrEmpty(text))
		{
			return text;
		}
		if (!string.IsNullOrEmpty(currentUserEmail))
		{
			return currentUserEmail;
		}
		if (SPContext.Current != null && SPContext.Current.Web != null && SPContext.Current.Web.CurrentUser != null && !string.IsNullOrEmpty(SPContext.Current.Web.CurrentUser.Email))
		{
			return SPContext.Current.Web.CurrentUser.Email;
		}
		return result;
	}

	public static AutodiscoverResponse Autodiscover(IEnumerable<AutodiscoverSetting> request, string emailAddress, ExchangeSettings exchangeSettings)
	{
		ExchangeWrapper exchangeWrapper = new ExchangeWrapper();
		AutodiscoverResponse autodiscoverResponse = exchangeWrapper.Autodiscover(request, emailAddress, exchangeSettings);
		if ((autodiscoverResponse.Error == AutodiscoverError.UnknownError || autodiscoverResponse.Error == AutodiscoverError.UnauthorizedUser) && exchangeSettings != null && !string.IsNullOrEmpty(exchangeSettings.AutodiscoverDomain))
		{
			string autodiscoverDomain = exchangeSettings.AutodiscoverDomain;
			exchangeSettings.AutodiscoverDomain = "autodiscover." + exchangeSettings.AutodiscoverDomain;
			ULS.SendTraceTag(2422864u, ULSCat.msoulscat_SEARCH_ExchangeIntegration, ULSTraceLevel.Medium, "Unable to autodiscover using {0} as autodiscover domain, trying {1}.", autodiscoverDomain, exchangeSettings.AutodiscoverDomain);
			AutodiscoverResponse result = exchangeWrapper.Autodiscover(request, emailAddress, exchangeSettings);
			exchangeSettings.AutodiscoverDomain = autodiscoverDomain;
			return result;
		}
		return autodiscoverResponse;
	}

	public static AutodiscoverResponse Autodiscover(IEnumerable<AutodiscoverSetting> request, string emailAddress, SPWebApplication webapp, string userAgent = "")
	{
		ExchangeSettings exchangeSettings = GetExchangeSettings(SPServiceContext.Current, webapp, userAgent);
		return Autodiscover(request, emailAddress, exchangeSettings);
	}

	public static ExchangeSettings GetExchangeSettings(SPServiceContext context, SPWebApplication webapp, string userAgent = "", string userEmail = "")
	{
		ExchangeSettings exchangeSettings = new ExchangeSettings();
		exchangeSettings.AutodiscoverDomain = GetAutodiscoverDomain(context, webapp);
		exchangeSettings.Realm = GetRealm(context, webapp, userEmail);
		if (string.IsNullOrEmpty(userEmail))
		{
			exchangeSettings.UserEmail = GetUserEmail();
		}
		else
		{
			exchangeSettings.UserEmail = userEmail;
		}
		if (context != null && context.SiteSubscriptionId != null)
		{
			exchangeSettings.SiteSubscriptionId = context.SiteSubscriptionId.Id.ToString();
		}
		exchangeSettings.UserAgent = userAgent;
		return exchangeSettings;
	}

	public static ExchangeSettings GetExchangeSettings(Guid siteSubscriptionId, SPWebApplication webapp, string userAgent = "", string userEmail = "")
	{
		SPServiceContext serviceContext = GetServiceContext(siteSubscriptionId, SPServiceApplicationUtilities.DefaultPartitionId);
		return GetExchangeSettings(serviceContext, webapp, userAgent, userEmail);
	}

	private static SPServiceContext GetServiceContext(Guid subGuid, Guid defaultGuid)
	{
		SPSiteSubscriptionIdentifier siteSubscriptionId = SPSiteSubscriptionIdentifier.Default;
		if (subGuid != defaultGuid)
		{
			siteSubscriptionId = new SPSiteSubscriptionIdentifier(subGuid);
		}
		return SPServiceContext.GetContext(SPServiceApplicationProxyGroup.Default, siteSubscriptionId);
	}
}
