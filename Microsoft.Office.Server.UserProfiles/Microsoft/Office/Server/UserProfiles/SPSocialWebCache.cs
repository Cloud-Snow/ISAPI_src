using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.Office.Server.Social;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class SPSocialWebCache : IDisposable
{
	private const string CachedWebKeyFormat = "Microfeed|{0}|{1}|{2}";

	private const string SystemAccount = "SHAREPOINT\\SYSTEM";

	private const string ThreadContextPersonalWebKey = "THREADCONTEXT_SPSocialWebCache_PersonalWeb";

	private Dictionary<string, SPWeb> m_webs;

	internal static SPWeb PersonalWeb
	{
		get
		{
			return SPThreadContext.Get("THREADCONTEXT_SPSocialWebCache_PersonalWeb") as SPWeb;
		}
		set
		{
			SPThreadContext.Set("THREADCONTEXT_SPSocialWebCache_PersonalWeb", value);
		}
	}

	private static string GetCacheKey(Guid siteId, Guid webId, bool elevated)
	{
		string text = (elevated ? "Admin" : "User");
		return string.Format(CultureInfo.InvariantCulture, "Microfeed|{0}|{1}|{2}", new object[3]
		{
			text,
			siteId.ToString("N"),
			webId.ToString("N")
		});
	}

	private static string GetCacheKey(string absoluteUri, bool elevated)
	{
		string text = (elevated ? "Admin" : "User");
		return string.Format(CultureInfo.InvariantCulture, "Microfeed|{0}|{1}|{2}", new object[3]
		{
			text,
			absoluteUri,
			string.Empty
		});
	}

	public SPSocialWebCache()
	{
		m_webs = new Dictionary<string, SPWeb>(StringComparer.OrdinalIgnoreCase);
	}

	private static bool AreUrlsEquivalent(string url1, string url2)
	{
		return string.Compare(UrlUtility.EnsureNoTrailingSlash(url1), UrlUtility.EnsureNoTrailingSlash(url2), StringComparison.OrdinalIgnoreCase) == 0;
	}

	public static SPSite GetSite(string absoluteUri, bool elevated)
	{
		SPSite sPSite = ((!elevated) ? new SPSite(absoluteUri) : new SPSite(absoluteUri, SPUserToken.SystemAccount));
		Microsoft.Office.Server.Social.SPSocialUtil.EnforceTenantCompatibility(SPServiceContext.Current, sPSite, throwIfIncompatible: true);
		return sPSite;
	}

	public SPWeb GetWeb(string absoluteUri, bool elevated)
	{
		return GetWeb(absoluteUri, elevated, elevated);
	}

	public SPWeb GetWeb(string absoluteUri, bool elevated, bool validateFormDigest)
	{
		using (new SPMonitoredScope("SPSocialWebCache.GetWeb: " + absoluteUri + "; elevated:" + elevated))
		{
			string cacheKey = GetCacheKey(absoluteUri, elevated);
			SPWeb sPWeb = null;
			if (m_webs.ContainsKey(cacheKey))
			{
				sPWeb = m_webs[cacheKey];
			}
			else
			{
				if (!elevated && SPContext.Current != null && AreUrlsEquivalent(SPContext.Current.Web.Url, absoluteUri))
				{
					return SPContext.Current.Web;
				}
				if (!elevated && PersonalWeb != null && AreUrlsEquivalent(PersonalWeb.Url, absoluteUri))
				{
					return PersonalWeb;
				}
				sPWeb = OpenWeb(absoluteUri, elevated);
				if (sPWeb == null)
				{
					throw new InvalidOperationException();
				}
				m_webs.Add(cacheKey, sPWeb);
			}
			if (validateFormDigest)
			{
				sPWeb.ValidateFormDigest();
			}
			return sPWeb;
		}
	}

	private static SPWeb OpenWeb(string url, bool elevated)
	{
		using (new SPMonitoredScope("SPSocialWebCache.OpenWeb: " + url + "; elevated:" + elevated))
		{
			SPWeb sPWeb = null;
			SPSite site = GetSite(url, elevated);
			return site.OpenWeb();
		}
	}

	public static SPSite GetSite(Guid siteId, bool elevated)
	{
		SPSite sPSite = ((!elevated) ? new SPSite(siteId) : new SPSite(siteId, SPUserToken.SystemAccount));
		Microsoft.Office.Server.Social.SPSocialUtil.EnforceTenantCompatibility(SPServiceContext.Current, sPSite, throwIfIncompatible: true);
		return sPSite;
	}

	public SPWeb GetWeb(Guid siteId, Guid webId, bool elevated)
	{
		return GetWeb(siteId, webId, elevated, validateFormDigest: false);
	}

	public SPWeb GetWeb(Guid siteId, Guid webId, bool elevated, bool validateFormDigest)
	{
		string cacheKey = GetCacheKey(siteId, webId, elevated);
		using (new SPMonitoredScope("SPSocialWebCache.GetWeb: " + cacheKey + "; elevated:" + elevated))
		{
			SPWeb sPWeb = null;
			if (m_webs.ContainsKey(cacheKey))
			{
				sPWeb = m_webs[cacheKey];
			}
			else
			{
				if (!elevated && SPContext.Current != null && SPContext.Current.Site != null && SPContext.Current.Site.ID == siteId && SPContext.Current.Web != null && SPContext.Current.Web.ID == webId)
				{
					return SPContext.Current.Web;
				}
				sPWeb = OpenWeb(siteId, webId, elevated);
				if (sPWeb == null)
				{
					throw new InvalidOperationException();
				}
				m_webs.Add(cacheKey, sPWeb);
				string cacheKey2 = GetCacheKey(sPWeb.Url, elevated);
				if (!m_webs.ContainsKey(cacheKey2))
				{
					m_webs.Add(cacheKey2, sPWeb);
				}
			}
			if (validateFormDigest)
			{
				sPWeb.ValidateFormDigest();
			}
			return sPWeb;
		}
	}

	private static SPWeb OpenWeb(Guid siteId, Guid webId, bool elevated)
	{
		using (new SPMonitoredScope("SPSocialWebCache.OpenWeb: " + siteId.ToString() + "/" + webId.ToString() + "; elevated:" + elevated))
		{
			SPWeb sPWeb = null;
			SPSite site = GetSite(siteId, elevated);
			return site.OpenWeb(webId);
		}
	}

	public void Dispose()
	{
		foreach (KeyValuePair<string, SPWeb> web in m_webs)
		{
			SPWeb value = web.Value;
			SPSite site = value.Site;
			value.Dispose();
			site?.Dispose();
		}
	}
}
