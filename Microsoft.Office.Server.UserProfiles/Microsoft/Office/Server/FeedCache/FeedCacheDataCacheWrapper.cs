using System;
using System.Collections.Generic;
using Microsoft.Office.Server.DistributedCaching;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.DistributedCaching.Utilities;

namespace Microsoft.Office.Server.FeedCache;

internal class FeedCacheDataCacheWrapper : SPDistributedCache
{
	internal override Type ClassType => GetType();

	public FeedCacheDataCacheWrapper()
		: this("FeedCache", TimeSpan.FromHours(168.0), SPDistributedCacheContainerType.DistributedActivityFeedCache, encryptData: false)
	{
	}

	internal FeedCacheDataCacheWrapper(string name, TimeSpan timeToLive, SPDistributedCacheContainerType containerType, bool encryptData)
		: base(name, timeToLive, containerType, encryptData)
	{
	}

	internal override bool CreateRegion(string regionName)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheDataCacheWrapper.BulkGet", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration))
		{
			return base.CreateRegion(regionName);
		}
	}

	internal override bool RemoveRegion(string regionName)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheDataCacheWrapper.BulkGet", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration))
		{
			return base.RemoveRegion(regionName);
		}
	}

	internal override SPDataCacheItemVersion Put(string key, object value, TimeSpan itemTTL, string regionName)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheDataCacheWrapper.Put", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration))
		{
			return base.Put(key, value, itemTTL, regionName);
		}
	}

	internal override SPDataCacheItemVersion Put(string key, object value, TimeSpan itemTTL, IEnumerable<string> tags, string regionName)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheDataCacheWrapper.Put", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration))
		{
			return base.Put(key, value, itemTTL, tags, regionName);
		}
	}

	internal override SPDataCacheItemVersion Put(string key, object value, SPDataCacheItemVersion oldVersion, TimeSpan itemTTL, string regionName)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheDataCacheWrapper.Put", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration))
		{
			return base.Put(key, value, oldVersion, itemTTL, regionName);
		}
	}

	internal override object GetObject(string key, out SPDataCacheItemVersion cacheItemVersion, string regionName)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheDataCacheWrapper.GetObject", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration))
		{
			return base.GetObject(key, out cacheItemVersion, regionName);
		}
	}

	internal override object GetObject(string key, string regionName)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheDataCacheWrapper.GetObject", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration))
		{
			return base.GetObject(key, regionName);
		}
	}

	internal override IEnumerable<KeyValuePair<string, object>> BulkGet(IEnumerable<string> keys, string regionName)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheDataCacheWrapper.BulkGet", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration))
		{
			return base.BulkGet(keys, regionName);
		}
	}

	internal override IEnumerable<SPDistributedCachedObjectsByTagsInRegion> GetObjectsByAnyTag(IEnumerable<SPDistributedCacheTagsRegionPair> tagsInRegion)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheDataCacheWrapper.GetObjectsByAnyTag", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration))
		{
			return base.GetObjectsByAnyTag(tagsInRegion);
		}
	}

	internal override IEnumerable<KeyValuePair<string, object>> GetObjectsByAnyTag(IEnumerable<string> tags, string regionName)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheDataCacheWrapper.GetObjectsByAnyTag", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration))
		{
			return base.GetObjectsByAnyTag(tags, regionName);
		}
	}

	internal override IEnumerable<KeyValuePair<string, object>> GetObjectsInRegion(string regionName)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheDataCacheWrapper.GetObjectsInRegion", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration))
		{
			return base.GetObjectsInRegion(regionName);
		}
	}

	internal override object GetAndLock(string key, TimeSpan timeout, out SPDataCacheLockHandle spLockHandle, string regionName)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheDataCacheWrapper.GetAndLock", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration))
		{
			return base.GetAndLock(key, timeout, out spLockHandle, regionName);
		}
	}

	internal override SPDataCacheItemVersion PutAndUnlock(string key, object value, SPDataCacheLockHandle spLockHandle, TimeSpan itemTTL, string regionName)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheDataCacheWrapper.PutAndUnlock", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration))
		{
			return base.PutAndUnlock(key, value, spLockHandle, itemTTL, regionName);
		}
	}

	internal override bool Remove(string key, string regionName)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheDataCacheWrapper.Remove", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_Call_Duration))
		{
			return base.Remove(key, regionName);
		}
	}
}
