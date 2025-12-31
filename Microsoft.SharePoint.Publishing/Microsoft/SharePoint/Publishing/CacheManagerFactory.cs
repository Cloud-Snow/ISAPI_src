using System;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.SharePoint.Publishing;

internal class CacheManagerFactory
{
	private delegate bool FlightCode();

	private const string ContextHttpKey = "_PUB_OCPR_Context";

	private const string GlobalHttpKey = "_PUB_OCPR_Global";

	private const string IsCacheManagerLoggedKey = "_PUB_OC_CM_LOGGED";

	internal static void LogCacheManagerUsage()
	{
		if (HttpContext.Current != null && !HttpContext.Current.Items.Contains("_PUB_OC_CM_LOGGED"))
		{
			ULS.SendTraceTag(6685076u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CacheManager requested and used.");
			HttpContext.Current.Items["_PUB_OC_CM_LOGGED"] = true;
		}
	}

	internal static bool ObjectCachePerRequestEnabled()
	{
		bool result = false;
		try
		{
			result = (SPContext.IsCurrentContextInitialized ? FlightEnabled("_PUB_OCPR_Context", delegate
			{
				bool flag = VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.ObjectCachePerRequest);
				if (flag)
				{
					if (SPContext.Current.Web == null)
					{
						ULS.SendTraceWithCallStackTag(7999695u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "SPWeb object not set on SPContext");
					}
					else if (SPContext.Current.Web.OptOutObjectCachePerRequest)
					{
						flag = false;
					}
				}
				return flag;
			}) : FlightEnabled("_PUB_OCPR_Global", () => VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.ObjectCachePerRequestGlobal)));
		}
		catch (Exception ex)
		{
			ULS.SendTraceWithCallStackTag(6369792u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Error reading ObjectCachePerRequest mode. {0}", ex.ToString());
		}
		return result;
	}

	private static bool FlightEnabled(string httpContextKey, FlightCode flightCode)
	{
		bool result = false;
		if (HttpContext.Current != null && HttpContext.Current.Items.Contains(httpContextKey) && bool.TryParse(HttpContext.Current.Items[httpContextKey] as string, out result))
		{
			return result;
		}
		result = flightCode();
		ULS.SendTraceTag(6369793u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ObjectCachePerRequest Global:{0}, Enabled:{1}", !SPContext.IsCurrentContextInitialized, result);
		if (result)
		{
			SPUserEngagement.WriteLog("ObjectCachePerRequestFlightEnabled");
		}
		if (HttpContext.Current != null)
		{
			HttpContext.Current.Items[httpContextKey] = result.ToString();
		}
		return result;
	}

	internal static ICacheManager GetManagerNoRefresh(SPSite site)
	{
		return GetManager(site, useContextSite: false, allowContextSiteOptimization: true, refreshIfNoContext: false);
	}

	public static ICacheManager GetManagerForContextSite()
	{
		return GetManager(null, useContextSite: true);
	}

	internal static IMobileCache GetMobileCacheForContextUri(bool inVaryByCustom = false)
	{
		IMobileCache result = null;
		if (SPAlternateUrl.ContextUri != null)
		{
			string requestUrl = SPAlternateUrl.ContextUri.ToString();
			using SPSite site = new SPSite(requestUrl);
			ICacheManager manager;
			if (inVaryByCustom)
			{
				using (new CacheManagerUtils.PrivateContextSite(site, disposeSites: true, allowSPContext: true))
				{
					manager = GetManager(site, useContextSite: false, allowContextSiteOptimization: false, refreshIfNoContext: false);
				}
			}
			else
			{
				manager = GetManager(site, useContextSite: false, allowContextSiteOptimization: false);
			}
			if (manager != null)
			{
				result = manager.MobileCache;
			}
		}
		return result;
	}

	public static ICacheManager GetManager(SPSite site, bool useContextSite = false, bool allowContextSiteOptimization = true, bool refreshIfNoContext = true)
	{
		LogCacheManagerUsage();
		if (ObjectCachePerRequestEnabled())
		{
			return CacheManagerByRequest.GetManager(site);
		}
		return CacheManager.GetManager(site, useContextSite, allowContextSiteOptimization, refreshIfNoContext);
	}

	public static ICacheManager TryGetManager(SPSite site)
	{
		LogCacheManagerUsage();
		if (ObjectCachePerRequestEnabled())
		{
			return CacheManagerByRequest.GetManager(site);
		}
		return CacheManager.TryGetManager(site);
	}
}
