using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Web;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Flighting.Runtime;

internal static class FlightContext
{
	public static KeyValuePair<string, string>[] GetKeyValuePairs(SPContext spContext = null)
	{
		List<KeyValuePair<string, string>> list = GetFarmContext().ToList();
		if (spContext != null)
		{
			string userLoginName = GetUserLoginName(spContext);
			list.Add(new KeyValuePair<string, string>("user", userLoginName));
			string siteSubscriptionId = GetSiteSubscriptionId(spContext);
			if (!string.IsNullOrWhiteSpace(siteSubscriptionId))
			{
				list.Add(new KeyValuePair<string, string>("tenant", siteSubscriptionId));
			}
			string companyId = GetCompanyId();
			if (!string.IsNullOrWhiteSpace(companyId) && !companyId.Equals(siteSubscriptionId, StringComparison.OrdinalIgnoreCase))
			{
				list.Add(new KeyValuePair<string, string>("CompanyId", companyId));
			}
			if (IsThreadCultureSet())
			{
				string uiLanguage = GetUiLanguage();
				list.Add(new KeyValuePair<string, string>("uilanguage", uiLanguage));
			}
			string value = GetReleaseTrack(spContext).ToString();
			list.Add(new KeyValuePair<string, string>("releasetrack", value));
		}
		string text = string.Join(",", list.Select((KeyValuePair<string, string> p) => $"{p.Key} = {p.Value}"));
		ULS.SendTraceTag(5911439u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Context values: {0}", text);
		return list.ToArray();
	}

	public static bool IsFarmContextChanged(Dictionary<string, string> oldFarmContextDict, Dictionary<string, string> newFarmContextDict)
	{
		if (oldFarmContextDict == null)
		{
			throw new ArgumentNullException("oldFarmContextDict");
		}
		if (newFarmContextDict == null)
		{
			throw new ArgumentNullException("newFarmContextDict");
		}
		string text = (oldFarmContextDict.ContainsKey("farm") ? oldFarmContextDict["farm"] : string.Empty);
		string value = (newFarmContextDict.ContainsKey("farm") ? newFarmContextDict["farm"] : string.Empty);
		string text2 = (oldFarmContextDict.ContainsKey("farmlabel") ? oldFarmContextDict["farmlabel"] : string.Empty);
		string value2 = (newFarmContextDict.ContainsKey("farmlabel") ? newFarmContextDict["farmlabel"] : string.Empty);
		if (text.Equals(value, StringComparison.OrdinalIgnoreCase))
		{
			return !text2.Equals(value2, StringComparison.OrdinalIgnoreCase);
		}
		return true;
	}

	public static KeyValuePair<string, string>[] GetMergedContextWithAnyLanguage(KeyValuePair<string, string>[] context, KeyValuePair<string, string>[] extraContext)
	{
		List<KeyValuePair<string, string>> list = new List<KeyValuePair<string, string>>();
		if (context != null && context.Any())
		{
			list.AddRange(context);
		}
		if (extraContext != null && extraContext.Any())
		{
			list.AddRange(extraContext);
		}
		list.Add(new KeyValuePair<string, string>("uilanguage", "any"));
		return list.ToArray();
	}

	public static string GetContextString(KeyValuePair<string, string>[] keyValuePairs)
	{
		if (keyValuePairs == null || !keyValuePairs.Any())
		{
			return string.Empty;
		}
		IEnumerable<string> values = keyValuePairs.Select((KeyValuePair<string, string> p) => p.Key + "=" + p.Value);
		return string.Join(", ", values);
	}

	public static string GetValue(KeyValuePair<string, string>[] keyValuePairs, string key)
	{
		string result = string.Empty;
		if (keyValuePairs != null && keyValuePairs.Any())
		{
			KeyValuePair<string, string>[] array = keyValuePairs.Where((KeyValuePair<string, string> pair) => pair.Key.Equals(key, StringComparison.OrdinalIgnoreCase)).ToArray();
			if (array.Length > 0)
			{
				result = array.First().Value;
			}
		}
		return result;
	}

	public static bool IsThreadCultureSet()
	{
		if (HttpContext.Current != null)
		{
			return HttpContext.Current.Items[Utility.IsThreadCultureSet] != null;
		}
		return false;
	}

	public static Dictionary<string, string> GetFarmContext()
	{
		Dictionary<string, string> dictionary = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
		SPFarm local = SPFarm.Local;
		if (local == null)
		{
			ULS.SendTraceTag(6398744u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.High, "SPFarm.Local returns null, no value is returned for farmContext");
			return dictionary;
		}
		if (!local.Id.Equals(Guid.Empty))
		{
			dictionary["farm"] = local.Id.ToString();
		}
		else
		{
			ULS.SendTraceTag(6398745u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.High, "Farm id equals to Guid.Empty, it is not added to the farmContext");
		}
		if (local.Properties.ContainsKey("farmlabel"))
		{
			string value = local.Properties["farmlabel"].ToString();
			if (!string.IsNullOrWhiteSpace(value))
			{
				dictionary["farmlabel"] = value;
			}
			else
			{
				ULS.SendTraceTag(6398746u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.High, "Farm label is null or white space, it is not added to the farmContext");
			}
		}
		else
		{
			ULS.SendTraceTag(6398747u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Farm label is not available in properties bag");
		}
		return dictionary;
	}

	private static string GetUserLoginName(SPContext spContext)
	{
		if (spContext != null && spContext.Web != null && spContext.Web.CurrentUser != null)
		{
			return spContext.Web.CurrentUser.LoginName;
		}
		if (Thread.CurrentPrincipal != null && Thread.CurrentPrincipal.Identity != null && Thread.CurrentPrincipal.Identity.Name != null)
		{
			return Thread.CurrentPrincipal.Identity.Name;
		}
		return string.Empty;
	}

	private static string GetSiteSubscriptionId(SPContext spContext)
	{
		if (spContext == null || spContext.SiteSubscription == null || spContext.SiteSubscription.Id == null)
		{
			ULS.SendTraceTag(6320778u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "SiteSubscriptionId is not available. spContext:{0}, spContext.SiteSubscription:{1}, spContext.SiteSubscription.Id:{2}", (spContext == null) ? "null" : "not null", (spContext == null) ? "n/a" : ((spContext.SiteSubscription == null) ? "null" : "not null"), (spContext == null || spContext.SiteSubscription == null) ? "n/a" : ((spContext.SiteSubscription.Id == null) ? "null" : "not null"));
			return null;
		}
		return spContext.SiteSubscription.Id.Id.ToString();
	}

	private static string GetCompanyId()
	{
		SPServiceContext current = SPServiceContext.Current;
		if (current == null)
		{
			ULS.SendTraceTag(6320779u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "SPServiceContext is not available");
			return null;
		}
		if (SPAuthenticationRealmCache.Current.TryGetAuthenticationRealm(current, out var authenticationRealm))
		{
			ULS.SendTraceTag(6123847u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Retrieved company id from cache: {0}", authenticationRealm);
			return authenticationRealm;
		}
		authenticationRealm = SPAuthenticationRealmCache.Current.RefreshAuthenticationRealm(SPServiceContext.Current);
		ULS.SendTraceTag(6123848u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "Refreshed company id in cache: {0}", authenticationRealm);
		return authenticationRealm;
	}

	private static string GetUiLanguage()
	{
		CultureInfo currentUICulture = CultureInfo.CurrentUICulture;
		return currentUICulture.Name;
	}

	public static SPTenantAdmin.ReleaseTrack GetReleaseTrack(SPContext spContext)
	{
		if (spContext == null || spContext.Web == null || spContext.Web.SiteSubscriptionSettingsCache == null)
		{
			ULS.SendTraceTag(5857673u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "SiteSubscriptionSettingsCache is not available");
			return SPTenantAdmin.ReleaseTrack.Default;
		}
		return spContext.Web.SiteSubscriptionSettingsCache.ReleaseTrack;
	}
}
