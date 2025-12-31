using System;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

internal sealed class SPAuthenticationRealmCache
{
	private const string AuthenticationRealmCacheName = "Authentication Realm Cache";

	private static SPAuthenticationRealmCache _current;

	private SPWeakReferenceMruCache<string, SPAuthenticationRealmCacheItem> _cache;

	public static SPAuthenticationRealmCache Current
	{
		get
		{
			if (_current == null)
			{
				_current = new SPAuthenticationRealmCache();
			}
			return _current;
		}
	}

	private SPAuthenticationRealmCache()
	{
		_cache = new SPWeakReferenceMruCache<string, SPAuthenticationRealmCacheItem>("Authentication Realm Cache", SPSecurityTokenServiceManager.LocalOrThrow.MinAuthenticationRealmCacheItems, SPSecurityTokenServiceManager.LocalOrThrow.MaxAuthenticationRealmCacheItems);
	}

	public bool TryGetAuthenticationRealm(SPServiceContext serviceContext, out string authenticationRealm)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		string key = serviceContext.SiteSubscriptionId.Id.ToString();
		authenticationRealm = null;
		if (!_cache.TryGetValue(key, out var value))
		{
			return false;
		}
		authenticationRealm = value.Realm;
		return true;
	}

	public string RefreshAuthenticationRealm(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		string text = SPSecurityTokenServiceDiscoveryManager.AuthenticationRealmForContext(serviceContext);
		AddAuthenticationRealm(serviceContext, text);
		return text;
	}

	private void AddAuthenticationRealm(SPServiceContext serviceContext, string authenticationRealm)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		string key = serviceContext.SiteSubscriptionId.Id.ToString();
		_cache.Add(key, new SPAuthenticationRealmCacheItem(authenticationRealm), GetExpiresAfter());
	}

	private DateTime GetExpiresAfter()
	{
		return DateTime.UtcNow + SPSecurityTokenServiceManager.LocalOrThrow.AuthenticationRealmCacheLifetime;
	}
}
