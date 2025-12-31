using System;
using System.IO;
using System.Runtime.Serialization;
using System.Text;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Query;

internal class SearchResultsCacheWrapper
{
	private const string DidRestrictGroupsKey = "WasGroupRestricted";

	private Query query;

	private string cacheKey;

	private Microsoft.Office.Server.Search.Query.ISearchResultsCache searchResultsCacheProvider;

	private bool isCached;

	private bool isException;

	internal bool IsCached => isCached;

	internal bool IsException => isException;

	internal SearchResultsCacheWrapper(Query currentQuery, Microsoft.Office.Server.Search.Query.ISearchResultsCache searchResultsCache)
	{
		query = currentQuery;
		searchResultsCacheProvider = searchResultsCache;
	}

	internal void Put(ResultTableCollection resultTableCollection)
	{
		if (!query.IsCacheAble)
		{
			return;
		}
		if (query.IsAuthenticatedAndCacheAble && (!resultTableCollection.Properties.ContainsKey("WasGroupRestricted") || !(bool)resultTableCollection.Properties["WasGroupRestricted"]))
		{
			ULS.SendTraceTag(4477398u, ULSCat.msoulscat_SEARCH_QueryCache, ULSTraceLevel.Unexpected, "SearchResultsCacheWrapper::Put() - Query seems to be cacheable, but didn't have the correct property or value in property bag");
		}
		else if (!string.IsNullOrEmpty(cacheKey))
		{
			if (searchResultsCacheProvider != null)
			{
				searchResultsCacheProvider.Put(cacheKey, resultTableCollection);
			}
			else
			{
				ULS.SendTraceTag(1401421u, ULSCat.msoulscat_SEARCH_QueryCache, ULSTraceLevel.Verbose, "SearchResultsCacheWrapper::Put() -Unable to Put since the cache is null = '{0}'");
			}
		}
		else
		{
			ULS.SendTraceTag(1401422u, ULSCat.msoulscat_SEARCH_QueryCache, ULSTraceLevel.Verbose, "SearchResultsCacheWrapper::Put() -Trying to do a Put with no cacheKey = '{0}'");
		}
	}

	private static string Serialize(ResultTableCollection resColl)
	{
		string text = string.Empty;
		DataContractSerializer dataContractSerializer = new DataContractSerializer(resColl.GetType());
		using (new SPMonitoredScope("Serialize", 100u))
		{
			using MemoryStream memoryStream = new MemoryStream();
			dataContractSerializer.WriteObject(memoryStream, resColl);
			byte[] array = new byte[memoryStream.Length];
			Array.Copy(memoryStream.GetBuffer(), array, array.Length);
			text = Encoding.UTF8.GetString(array);
		}
		ULS.SendTraceTag(1401423u, ULSCat.msoulscat_SEARCH_QueryCache, ULSTraceLevel.Verbose, "SearchResultsCacheWrapper::Serialize() -Size of serialized search results = '{0}'", text.Length);
		return text;
	}

	internal ResultTableCollection Get()
	{
		ResultTableCollection resultTableCollection = null;
		if (query.IsCacheAble)
		{
			using (new SPMonitoredScope("SearchResultsCacheWrapper::Get", 500u))
			{
				if (searchResultsCacheProvider != null)
				{
					cacheKey = Microsoft.Office.Server.Search.Query.SearchCacheKeyGenerator.GetKey(query.QueryProperties, Microsoft.Office.Server.Search.Query.CacheSettingsReader.CacheKeyPrefix(query.WebApplication));
					_ = string.Empty;
					try
					{
						resultTableCollection = searchResultsCacheProvider.Get(cacheKey) as ResultTableCollection;
					}
					catch (Exception)
					{
						isException = true;
					}
					if (resultTableCollection != null)
					{
						isCached = true;
					}
					else
					{
						ULS.SendTraceTag(1401424u, ULSCat.msoulscat_SEARCH_QueryCache, ULSTraceLevel.Medium, "SearchResultsCacheWrapper::Get() - Unable to Deserialize the obtained value from the cache");
					}
				}
				else
				{
					ULS.SendTraceTag(1401426u, ULSCat.msoulscat_SEARCH_QueryCache, ULSTraceLevel.Verbose, "SearchResultsCacheWrapper::Get() -Unable to Get since the cache is null = '{0}'");
				}
			}
		}
		return resultTableCollection;
	}

	internal static ResultTableCollection Deserialize(string properties)
	{
		ResultTableCollection result = null;
		if (string.IsNullOrEmpty(properties))
		{
			return result;
		}
		using (new SPMonitoredScope("Deserialize", 100u))
		{
			using StringReader input = new StringReader(properties);
			using XmlReader reader = XmlReader.Create(input);
			DataContractSerializer dataContractSerializer = new DataContractSerializer(typeof(ResultTableCollection));
			return (ResultTableCollection)dataContractSerializer.ReadObject(reader, verifyObjectName: true);
		}
	}
}
