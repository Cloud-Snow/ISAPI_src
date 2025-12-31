using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Threading;
using Microsoft.Ceres.Common.Utils;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

internal class UrlMapper
{
	private sealed class MappingCacheEntry
	{
		public IDictionary<string, string> UrlMapping { get; set; }

		public IDictionary<string, string> ReverseUrlMapping { get; set; }
	}

	private static readonly Microsoft.Office.Server.Search.Administration.UrlMapper instance = new Microsoft.Office.Server.Search.Administration.UrlMapper();

	private readonly ConcurrentDictionary<Pair<Guid, SPUrlZone>, MappingCacheEntry> cache = new ConcurrentDictionary<Pair<Guid, SPUrlZone>, MappingCacheEntry>();

	private readonly Timer cacheRefresher;

	private int started;

	public static Microsoft.Office.Server.Search.Administration.UrlMapper Instance()
	{
		instance.Start();
		return instance;
	}

	private void Start()
	{
		if (Interlocked.CompareExchange(ref started, 1, 0) == 0)
		{
			cacheRefresher.Change(300000, -1);
		}
	}

	private UrlMapper()
	{
		cacheRefresher = new Timer(RefreshCache, null, -1, -1);
	}

	private void RefreshCache(object state)
	{
		try
		{
			DateTime utcNow = DateTime.UtcNow;
			ICollection<Pair<Guid, SPUrlZone>> keys = cache.Keys;
			int num = 0;
			foreach (Pair<Guid, SPUrlZone> item in keys)
			{
				try
				{
					cache[item] = GetNewCacheEntry(item);
					num++;
				}
				catch (ThreadAbortException)
				{
				}
				catch (OutOfMemoryException outOfMemoryException)
				{
					CleanAndStop(outOfMemoryException);
					return;
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(3539392u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "Caught exception while refreshing cache entry {0}: {1}", item, ex2);
					cache.TryRemove(item, out var _);
				}
			}
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose))
			{
				DateTime utcNow2 = DateTime.UtcNow;
				ULS.SendTraceTag(2623139u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Refreshed {0} cache entries in {1} ms.", num, (utcNow2 - utcNow).TotalMilliseconds);
			}
		}
		catch (ThreadAbortException)
		{
		}
		catch (OutOfMemoryException outOfMemoryException2)
		{
			CleanAndStop(outOfMemoryException2);
			return;
		}
		catch (Exception ex4)
		{
			ULS.SendTraceTag(3539393u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "Caught exception while refreshing cache: {0}", ex4);
		}
		cacheRefresher.Change(600000, -1);
	}

	private void CleanAndStop(OutOfMemoryException outOfMemoryException)
	{
		ULS.SendTraceTag(3539394u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "OutOfMemoryException caught: {0}. Cleaning cache and stopping worker.", outOfMemoryException);
		cache.Clear();
		Interlocked.Exchange(ref started, 0);
	}

	internal void GetUrlMapping(QueryProperties properties)
	{
		if (properties.UrlZone != SPUrlZone.Default)
		{
			DateTime utcNow = DateTime.UtcNow;
			Pair<Guid, SPUrlZone> key = Pair.Of(properties.PartitionId, properties.UrlZone);
			if (!cache.TryGetValue(key, out var value))
			{
				value = cache.GetOrAdd(key, GetNewCacheEntry);
			}
			properties._Properties.InternalSet("defaultUrl", value.UrlMapping);
			properties._Properties.InternalSet("zoneUrl", value.ReverseUrlMapping);
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose))
			{
				DateTime utcNow2 = DateTime.UtcNow;
				ULS.SendTraceTag(2623168u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Created mapping structures in {0} ms. UrlMapping: {1}, ReverseUrlMapping: {2}", (utcNow2 - utcNow).TotalMilliseconds, value.UrlMapping.ConcatenateToString(), value.ReverseUrlMapping.ConcatenateToString());
			}
		}
	}

	private static MappingCacheEntry GetNewCacheEntry(Pair<Guid, SPUrlZone> properties)
	{
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		Dictionary<string, string> dictionary2 = new Dictionary<string, string>();
		SPSiteSubscription sPSiteSubscription = null;
		if (properties.First != Guid.Empty)
		{
			sPSiteSubscription = SPSiteSubscription.Create(properties.First);
		}
		if (sPSiteSubscription != null)
		{
			IEnumerator<SPSite> typedEnumerator = sPSiteSubscription.Sites.GetTypedEnumerator<SPSite>();
			while (typedEnumerator.MoveNext())
			{
				using SPSite site = typedEnumerator.Current;
				ExtractMapping(properties, site, dictionary, dictionary2);
			}
		}
		else
		{
			SPFarm local = SPFarm.Local;
			SPWebServiceCollection sPWebServiceCollection = new SPWebServiceCollection(local);
			foreach (SPWebService item in sPWebServiceCollection)
			{
				SPWebApplicationCollection webApplications = item.WebApplications;
				foreach (SPWebApplication item2 in webApplications)
				{
					if (item2.IsAdministrationWebApplication)
					{
						continue;
					}
					foreach (SPSite site2 in item2.Sites)
					{
						ExtractMapping(properties, site2, dictionary, dictionary2);
					}
				}
			}
			foreach (SPAlternateUrlCollection alternateUrlCollection in local.AlternateUrlCollections)
			{
				SPAlternateUrl responseUrl = alternateUrlCollection.GetResponseUrl(properties.Second, withFallback: false);
				if (responseUrl == null)
				{
					continue;
				}
				string leftPart = new Uri(responseUrl.IncomingUrl).GetLeftPart(UriPartial.Authority);
				if (dictionary2.ContainsKey(leftPart))
				{
					continue;
				}
				SPAlternateUrl responseUrl2 = alternateUrlCollection.GetResponseUrl(SPUrlZone.Default);
				if (responseUrl2 != null)
				{
					string leftPart2 = responseUrl2.Uri.GetLeftPart(UriPartial.Authority);
					if (!dictionary.ContainsKey(leftPart2))
					{
						dictionary[leftPart2] = leftPart;
						dictionary2[leftPart] = leftPart2;
					}
				}
			}
		}
		MappingCacheEntry mappingCacheEntry = new MappingCacheEntry();
		mappingCacheEntry.ReverseUrlMapping = dictionary2;
		mappingCacheEntry.UrlMapping = dictionary;
		return mappingCacheEntry;
	}

	private static void ExtractMapping(Pair<Guid, SPUrlZone> properties, SPSite site, IDictionary<string, string> urlMapping, IDictionary<string, string> reverseUrlMapping)
	{
		Uri uri = new Uri(site.Url);
		Uri uri2 = SPFarm.Local.AlternateUrlCollections.RebaseUriWithAlternateUri(uri, properties.Second);
		if (uri != uri2)
		{
			string leftPart = uri.GetLeftPart(UriPartial.Authority);
			string key = (urlMapping[leftPart] = uri2.GetLeftPart(UriPartial.Authority));
			reverseUrlMapping[key] = leftPart;
		}
	}
}
