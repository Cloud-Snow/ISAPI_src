using System.Collections.Generic;
using Microsoft.Office.Server.Microfeed;

namespace Microsoft.Office.Server.FeedCache;

internal static class FeedCacheRepopulation
{
	internal static Microsoft.Office.Server.FeedCache.GetLastModifiedTimes s_lmtRepopulationDelegates = GetLMTRepopulationDelegates();

	internal static Dictionary<Microsoft.Office.Server.FeedCache.FeedCacheEntityType, Microsoft.Office.Server.FeedCache.GetRecentEntries> s_getRecentEntityDelegateMap = GetRecentEntityDelegateMap();

	private static Microsoft.Office.Server.FeedCache.GetLastModifiedTimes GetLMTRepopulationDelegates()
	{
		return SPMicrofeedManager.GetLastModifiedTimes;
	}

	private static Dictionary<Microsoft.Office.Server.FeedCache.FeedCacheEntityType, Microsoft.Office.Server.FeedCache.GetRecentEntries> GetRecentEntityDelegateMap()
	{
		Dictionary<Microsoft.Office.Server.FeedCache.FeedCacheEntityType, Microsoft.Office.Server.FeedCache.GetRecentEntries> dictionary = new Dictionary<Microsoft.Office.Server.FeedCache.FeedCacheEntityType, Microsoft.Office.Server.FeedCache.GetRecentEntries>();
		dictionary.Add(Microsoft.Office.Server.FeedCache.FeedCacheEntityType.User, SPMicrofeedManager.GetRecentEntries);
		dictionary.Add(Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Site, SPMicrofeedManager.GetRecentEntries);
		return dictionary;
	}

	internal static Microsoft.Office.Server.FeedCache.GetRecentEntries GetEntityRepopulationCallback(Microsoft.Office.Server.FeedCache.FeedCacheEntityType entityType)
	{
		Microsoft.Office.Server.FeedCache.GetRecentEntries value = null;
		s_getRecentEntityDelegateMap.TryGetValue(entityType, out value);
		return value;
	}

	internal static bool DoesEntityRepopulationCallbackExist(Microsoft.Office.Server.FeedCache.FeedCacheEntityType entityType)
	{
		return s_getRecentEntityDelegateMap.ContainsKey(entityType);
	}
}
