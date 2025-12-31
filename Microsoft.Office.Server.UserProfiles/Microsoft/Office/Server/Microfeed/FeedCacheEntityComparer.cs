using System.Collections.Generic;
using Microsoft.Office.Server.FeedCache;

namespace Microsoft.Office.Server.Microfeed;

internal class FeedCacheEntityComparer : IEqualityComparer<Microsoft.Office.Server.FeedCache.FeedCacheEntity>
{
	public bool Equals(Microsoft.Office.Server.FeedCache.FeedCacheEntity x, Microsoft.Office.Server.FeedCache.FeedCacheEntity y)
	{
		return x.ListOrUniqueID == y.ListOrUniqueID;
	}

	public int GetHashCode(Microsoft.Office.Server.FeedCache.FeedCacheEntity obj)
	{
		return obj.ListOrUniqueID.GetHashCode();
	}
}
