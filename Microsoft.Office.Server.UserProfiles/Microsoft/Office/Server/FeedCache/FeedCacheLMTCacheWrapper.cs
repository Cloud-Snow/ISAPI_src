using System;
using Microsoft.SharePoint.DistributedCaching.Utilities;

namespace Microsoft.Office.Server.FeedCache;

internal class FeedCacheLMTCacheWrapper : Microsoft.Office.Server.FeedCache.FeedCacheDataCacheWrapper
{
	internal override Type ClassType => GetType();

	public FeedCacheLMTCacheWrapper()
		: base("FeedCache", TimeSpan.FromHours(168.0), SPDistributedCacheContainerType.DistributedActivityFeedLMTCache, encryptData: false)
	{
	}
}
