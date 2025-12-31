using System;
using System.Collections.Generic;
using System.Threading;
using Microsoft.Office.Server.Administration;

namespace Microsoft.Office.Server.FeedCache;

internal sealed class ThreadProcParamsGetRemoteFeeds
{
	internal Guid ClientId { get; set; }

	internal Microsoft.Office.Server.FeedCache.FeedCacheImplementation FeedCache { get; set; }

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy UserProfileApplicationProxy { get; set; }

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection RemoteEntries { get; set; }

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntity RequestingEntity { get; set; }

	internal List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair> EntityListForProxy { get; set; }

	internal Dictionary<string, object> UrlUPAMapping { get; set; }

	internal int MaxItemsPerEntity { get; set; }

	internal Guid ULSCorrelationId { get; set; }

	internal Exception Exception { get; set; }

	internal ManualResetEvent Event { get; set; }
}
