using System.Collections.Generic;
using System.Threading;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class LocationCacheManager
{
	private static IDictionary<string, Microsoft.Office.Server.Search.Administration.LocationCache> _LocationCaches = new Dictionary<string, Microsoft.Office.Server.Search.Administration.LocationCache>();

	private static object _CacheCreatorLock = null;

	private static object CacheCreatorLock
	{
		get
		{
			if (_CacheCreatorLock == null)
			{
				object value = new object();
				Interlocked.CompareExchange(ref _CacheCreatorLock, value, null);
			}
			return _CacheCreatorLock;
		}
	}

	internal static Microsoft.Office.Server.Search.Administration.LocationCache GetLocationCache(SearchServiceApplication searchApp)
	{
		return GetLocationCache(searchApp, forceRefresh: false);
	}

	internal static Microsoft.Office.Server.Search.Administration.LocationCache GetLocationCache(SearchServiceApplication searchApp, bool forceRefresh)
	{
		if (searchApp == null)
		{
			return null;
		}
		lock (CacheCreatorLock)
		{
			if (!_LocationCaches.TryGetValue(searchApp.Name, out var value))
			{
				ULS.SendTraceTag(1684826419u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, GetLogPrefix(searchApp.DisplayName) + "Creating new Location cache");
				value = new Microsoft.Office.Server.Search.Administration.LocationCache(searchApp);
				_LocationCaches.Add(searchApp.Name, value);
			}
			else if (forceRefresh)
			{
				ULS.SendTraceTag(1684826420u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, GetLogPrefix(searchApp.DisplayName) + "Force refreshing the Location cache");
				if (_LocationCaches.ContainsKey(searchApp.Name))
				{
					ULS.SendTraceTag(1684826421u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, GetLogPrefix(searchApp.DisplayName) + "Deleting the Location cache");
					_LocationCaches.Remove(searchApp.Name);
				}
				ULS.SendTraceTag(1684826422u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, GetLogPrefix(searchApp.DisplayName) + "ForceRefresh: Creating new Location cache");
				value = new Microsoft.Office.Server.Search.Administration.LocationCache(searchApp);
				_LocationCaches.Add(searchApp.Name, value);
			}
			return value;
		}
	}

	internal static Microsoft.Office.Server.Search.Administration.LocationCache GetLocationCache(SearchServiceApplicationProxy searchProxy, bool forceRefresh)
	{
		if (searchProxy == null)
		{
			return null;
		}
		lock (CacheCreatorLock)
		{
			if (!_LocationCaches.TryGetValue(searchProxy.Name, out var value))
			{
				ULS.SendTraceTag(1684826423u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, GetLogPrefix(searchProxy.Name) + "Creating new Location cache");
				value = new Microsoft.Office.Server.Search.Administration.LocationCache(searchProxy);
				_LocationCaches.Add(searchProxy.Name, value);
			}
			else if (forceRefresh)
			{
				ULS.SendTraceTag(1684826424u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, GetLogPrefix(searchProxy.Name) + "Force refreshing the Location cache");
				if (_LocationCaches.ContainsKey(searchProxy.Name))
				{
					ULS.SendTraceTag(1684826425u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, GetLogPrefix(searchProxy.Name) + "Deleting the Location cache");
					_LocationCaches.Remove(searchProxy.Name);
				}
				ULS.SendTraceTag(1684826672u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, GetLogPrefix(searchProxy.Name) + "ForceRefresh: Creating new Location cache");
				value = new Microsoft.Office.Server.Search.Administration.LocationCache(searchProxy);
				_LocationCaches.Add(searchProxy.Name, value);
			}
			return value;
		}
	}

	private static string GetLogPrefix(string appName)
	{
		return $"'{appName}', location cache manager: ";
	}
}
