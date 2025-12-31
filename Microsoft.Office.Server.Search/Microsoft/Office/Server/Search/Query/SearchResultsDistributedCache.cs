using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Query;

internal class SearchResultsDistributedCache : Microsoft.Office.Server.Search.Query.ISearchResultsCache
{
	private Microsoft.Office.Server.Search.Query.SearchDistributedCache distributedCacheForSearchResults;

	public bool IsValid
	{
		get
		{
			bool result = false;
			string key = "dummyKey";
			string text = "dummyValue";
			try
			{
				distributedCacheForSearchResults.Put(key, text);
				string text2 = distributedCacheForSearchResults.GetObject(key) as string;
				result = text == text2;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1401372u, ULSCat.msoulscat_SEARCH_QueryCache, ULSTraceLevel.Unexpected, "DistributedSearchResultsCache::IsValid - Failed due to exception = '{0}'", ex.ToString());
			}
			return result;
		}
	}

	internal SearchResultsDistributedCache(TimeSpan TTL)
	{
		distributedCacheForSearchResults = new Microsoft.Office.Server.Search.Query.SearchDistributedCache(TTL);
	}

	public void Put(string key, object value)
	{
		distributedCacheForSearchResults.PutAsynchronous(key, value);
	}

	public object Get(string key)
	{
		object obj = null;
		try
		{
			using (new SPMonitoredScope("DistributedSearchResultsCache::Get", 500u))
			{
				return distributedCacheForSearchResults.GetObject(key);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1401371u, ULSCat.msoulscat_SEARCH_QueryCache, ULSTraceLevel.Unexpected, "DistributedSearchResultsCache::Get() - Failed due to exception = '{0}'", ex.ToString());
			throw;
		}
	}
}
