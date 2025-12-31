using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Threading;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.DistributedCaching;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.UserProfiles.Cache;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.FeedCache;

internal sealed class FeedCacheImplementation
{
	private enum RepopulationType
	{
		Normal,
		Force,
		Never
	}

	private Microsoft.Office.Server.Administration.UserProfileApplication m_UPA;

	private TimeSpan m_feedCacheTTL;

	private TimeSpan m_feedCacheLMTDeltaTTL;

	private TimeSpan m_feedCacheLMTTTL;

	private TimeSpan m_remoteFarmRepopulationInterval;

	private TimeSpan m_entityCleanupLockDuration;

	private static Microsoft.Office.Server.FeedCache.FeedCacheDataCacheWrapper s_dataCacheWrapper = null;

	private static Microsoft.Office.Server.FeedCache.FeedCacheLMTCacheWrapper s_lmtCacheWrapper = null;

	private static long s_nextTryTicks = 0L;

	private static List<string> s_localURLs = new List<string>();

	private static object s_syncObject = new object();

	private static readonly SPReaderWriterLock s_dataCachelock = new SPReaderWriterLock("FeedCacheDataCache", ULSCat.msoulscat_SPS_FeedCache, 100, LockRecursionPolicy.NoRecursion, 1000);

	private static readonly SPReaderWriterLock s_lmtCachelock = new SPReaderWriterLock("FeedCacheLMTCache", ULSCat.msoulscat_SPS_FeedCache, 100, LockRecursionPolicy.NoRecursion, 1000);

	private Microsoft.Office.Server.Administration.UserProfileApplication UPA => m_UPA;

	private static List<string> LocalURLs => s_localURLs;

	private Microsoft.Office.Server.FeedCache.FeedCacheDataCacheWrapper DataCacheWrapper
	{
		get
		{
			if (s_dataCacheWrapper == null)
			{
				GetDataCacheWrapper(ref s_dataCacheWrapper, s_dataCachelock);
			}
			return s_dataCacheWrapper;
		}
	}

	private Microsoft.Office.Server.FeedCache.FeedCacheLMTCacheWrapper LMTCacheWrapper
	{
		get
		{
			if (s_lmtCacheWrapper == null)
			{
				GetDataCacheWrapper(ref s_lmtCacheWrapper, s_lmtCachelock);
			}
			return s_lmtCacheWrapper;
		}
	}

	private TimeSpan FeedCacheTTL
	{
		get
		{
			if (m_feedCacheTTL <= TimeSpan.Zero)
			{
				m_feedCacheTTL = TimeSpan.FromHours(UPA.FeedCacheTTLHours);
			}
			return m_feedCacheTTL;
		}
	}

	private TimeSpan FeedCacheLMTTTL
	{
		get
		{
			if (m_feedCacheLMTTTL <= TimeSpan.Zero)
			{
				m_feedCacheLMTTTL = FeedCacheTTL.Add(FeedCacheLMTDeltaTTL);
			}
			return m_feedCacheLMTTTL;
		}
	}

	private TimeSpan FeedCacheLMTDeltaTTL
	{
		get
		{
			if (m_feedCacheLMTDeltaTTL <= TimeSpan.Zero)
			{
				m_feedCacheLMTDeltaTTL = TimeSpan.FromHours(UPA.FeedCacheLastModifiedTimeTtlDeltaHours);
			}
			return m_feedCacheLMTDeltaTTL;
		}
	}

	private int FeedCacheObjectCountLimit => UPA.FeedCacheObjectCountLimit;

	private int FeedCacheRoomForGrowth => UPA.FeedCacheRoomForGrowth;

	private TimeSpan RemoteFarmRepopulationInterval
	{
		get
		{
			if (m_remoteFarmRepopulationInterval <= TimeSpan.Zero)
			{
				m_remoteFarmRepopulationInterval = TimeSpan.FromMinutes(UPA.FeedCacheRemoteFarmRepopulationIntervalMinutes);
			}
			return m_remoteFarmRepopulationInterval;
		}
	}

	private TimeSpan EntityCleanupLockDuration
	{
		get
		{
			if (m_entityCleanupLockDuration <= TimeSpan.Zero)
			{
				m_entityCleanupLockDuration = TimeSpan.FromSeconds(120.0);
			}
			return m_entityCleanupLockDuration;
		}
	}

	private string LastModifiedTimeRegionName => "LMT";

	internal FeedCacheImplementation(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_UPA = userProfileApplicationProxy.UserProfileApplication;
		if (null == m_UPA)
		{
			throw new ArgumentException("", "userProfileApplicationProxy");
		}
	}

	internal FeedCacheImplementation(Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication)
	{
		if (null == userProfileApplication)
		{
			throw new ArgumentNullException("userProfileApplication");
		}
		m_UPA = userProfileApplication;
	}

	private static void GetDataCacheWrapper<T>(ref T dataCacheWrapper, SPReaderWriterLock dataCachelock) where T : class, new()
	{
		bool flag = false;
		Exception innerException = null;
		using IDisposable disposable = dataCachelock.TryAcquireWriterLock();
		if (dataCacheWrapper == null && disposable != null)
		{
			try
			{
				if (DateTime.UtcNow.Ticks < s_nextTryTicks)
				{
					ULS.SendTraceTag(2204422u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.GetDataCacheWrapper - Not trying to create DataCacheWrapper as we tried recently. SPDistributedCache is probably down.");
					flag = true;
				}
				else
				{
					dataCacheWrapper = new T();
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2204423u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "FeedCacheImplementation.GetDataCacheWrapper - Encountered exception: {0} while trying to create a SPDistributedCache object. SPDistributedCache is probably down.", ex);
				innerException = ex;
			}
		}
		if (dataCacheWrapper == null)
		{
			if (disposable == null)
			{
				ULS.SendTraceTag(2151320u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.GetDataCacheWrapper - Unable to get the lock to create SPDistributedCache object. Another thread is still trying to create a DataCache and SPDistributedCache is probably down.");
			}
			else
			{
				ULS.SendTraceTag(2159182u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "FeedCacheImplementation.GetDataCacheWrapper - Unable to create DataCacheWrapper. SPDistributedCache is probably down.");
			}
			if (!flag)
			{
				s_nextTryTicks = DateTime.UtcNow.AddMilliseconds(30000.0).Ticks;
			}
			throw new Microsoft.Office.Server.FeedCache.FeedCacheException(StringResourceManager.GetString("FeedCache_Error_SPDistributedCacheDown"), innerException);
		}
	}

	internal bool AddFeedEntry(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntry entry)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.AddFeedEntry", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Duration))
		{
			return AddFeedEntryInternal(entity, entry);
		}
	}

	private bool AddFeedEntryInternal(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntry entry, bool isRemote = false)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entry == null)
		{
			throw new ArgumentNullException("entry");
		}
		checked
		{
			using (Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.AddFeedEntryInternal"))
			{
				bool flag = false;
				bool anotherCleanupInProgress = false;
				Microsoft.Office.Server.FeedCache.LMTEntry lMTEntry = GetLastModifiedTime(entity, entity);
				TimeSpan timeSpan = GetCacheTTL(entry.EntryModifiedUtcTime);
				if (lMTEntry == null || lMTEntry.LastModifiedUtcTime == DateTime.MinValue)
				{
					lMTEntry = new Microsoft.Office.Server.FeedCache.LMTEntry(entry.EntryModifiedUtcTime);
				}
				if (sPMicroblogUsageMonitoredScope.TelemetryEntry.FeedCacheImpl_AddEntry_LMTMaxEntryCount < lMTEntry.EntryCount)
				{
					sPMicroblogUsageMonitoredScope.TelemetryEntry.FeedCacheImpl_AddEntry_LMTMaxEntryCount = lMTEntry.EntryCount;
				}
				if (lMTEntry.EntryCount >= FeedCacheObjectCountLimit)
				{
					DateTime earliestEntryUtcTime = DateTime.MinValue;
					try
					{
						lMTEntry = PerformEntityCleanup(entity, lMTEntry, timeSpan, out earliestEntryUtcTime, out anotherCleanupInProgress);
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(2381065u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.AddFeedEntryInternal() - Unexpected exception in PerformEntityCleanup: {0}", ex);
					}
					if (entry.EntryModifiedUtcTime < earliestEntryUtcTime)
					{
						anotherCleanupInProgress = (flag = true);
					}
				}
				if (!flag)
				{
					entry.InitProperties(entity);
					if (!PutInEntityRegion(entity, entry, timeSpan, isRemote))
					{
						return false;
					}
					timeSpan = GetCacheLMTTTL(timeSpan);
					if (lMTEntry == null || lMTEntry.LastModifiedUtcTime == DateTime.MinValue)
					{
						lMTEntry = new Microsoft.Office.Server.FeedCache.LMTEntry(entry.EntryModifiedUtcTime);
					}
					else
					{
						long ticksForDateTime = GetTicksForDateTime(lMTEntry.LastModifiedUtcTime);
						long ticksForDateTime2 = GetTicksForDateTime(entry.EntryModifiedUtcTime);
						if (ticksForDateTime2 > ticksForDateTime)
						{
							int num = (int)unchecked(checked(ticksForDateTime2 - ticksForDateTime) / Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.NumTicksPerBucket);
							lMTEntry.ActivityBitmask <<= num - 1;
							lMTEntry.ActivityBitmask = (lMTEntry.ActivityBitmask << 1) | 1;
						}
						else if (ticksForDateTime2 < ticksForDateTime)
						{
							int num2 = (int)unchecked(checked(ticksForDateTime - ticksForDateTime2) / Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.NumTicksPerBucket);
							lMTEntry.ActivityBitmask |= unchecked((ulong)(1L << num2));
						}
						if (entry.EntryModifiedUtcTime > lMTEntry.LastModifiedUtcTime)
						{
							lMTEntry.LastModifiedUtcTime = entry.EntryModifiedUtcTime;
						}
						Microsoft.Office.Server.FeedCache.LMTEntry lMTEntry2 = lMTEntry;
						lMTEntry2.EntryCount = (ushort)unchecked((int)checked(unchecked((uint)lMTEntry2.EntryCount) + 1u));
					}
				}
				if (!anotherCleanupInProgress)
				{
					if (isRemote && (!lMTEntry.RemoteQueryUtcTime.HasValue || lMTEntry.RemoteQueryUtcTime < entry.EntryModifiedUtcTime))
					{
						lMTEntry.RemoteQueryUtcTime = entry.EntryModifiedUtcTime;
					}
					ULS.SendTraceTag(2365317u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "FeedCacheImplementation.AddFeedEntryInternal: New LMT entry being writen: LMT: {0}, bitmask: {1:X}, query time: {2}", lMTEntry.LastModifiedUtcTime, lMTEntry.ActivityBitmask, lMTEntry.RemoteQueryUtcTime);
					if (!PutInLMTRegion(entity.CacheIdentifier, lMTEntry, timeSpan, null))
					{
						return false;
					}
				}
				if (!isRemote)
				{
					AddToLocalUrls(entity);
				}
			}
			return true;
		}
	}

	internal bool AddFeedEntries(Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection entries)
	{
		if (entries == null || entries.Count == 0)
		{
			throw new ArgumentNullException("entries");
		}
		Guid partitionID = entries.PartitionID;
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.AddFeedEntries", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Duration))
		{
			bool flag = true;
			foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntry entry in entries)
			{
				if (entry.CacheRegionEntity.PartitionID != partitionID)
				{
					ULS.SendTraceTag(2214047u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "FeedCacheImplementation.AddFeedEntries: Unexpected X-Tenant query");
					throw new InvalidOperationException();
				}
				flag &= AddFeedEntryInternal(entry.CacheRegionEntity, entry);
			}
			return flag;
		}
	}

	internal bool RemoveFeedEntry(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntry entry)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entry == null)
		{
			throw new ArgumentNullException("entry");
		}
		return RemoveFeedEntry(entity, entry, addDeletionMarker: true);
	}

	private bool RemoveFeedEntry(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntry entry, bool addDeletionMarker)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entry == null)
		{
			throw new ArgumentNullException("entry");
		}
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.RemoveFeedEntry", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Duration))
		{
			bool flag = true;
			entry.InitProperties(entity);
			try
			{
				flag &= DataCacheWrapper.Remove(entry.CacheIdentifier, entity.CacheRegionName);
				if (addDeletionMarker)
				{
					AddDeletionMarker(entity, DateTime.UtcNow);
				}
			}
			catch (Exception ex)
			{
				if (ex is SPDistributedCacheRegionNotFoundException)
				{
					ULS.SendTraceTag(1074251u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.RemoveFeedEntry() - Region not found, so no need to remove");
					return true;
				}
				ULS.SendTraceTag(1074252u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.RemoveFeedEntry() - Unexpected exception while trying to remove an entity's feed: {0}", ex);
				throw;
			}
			return flag;
		}
	}

	private bool AddDeletionMarker(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, DateTime lastDeleted)
	{
		Microsoft.Office.Server.FeedCache.FeedCacheEntry feedCacheEntry = new Microsoft.Office.Server.FeedCache.FeedCacheEntry("Del", entity);
		feedCacheEntry.EntryModifiedUtcTime = lastDeleted;
		List<string> list = ComputeEntryTags(feedCacheEntry, entity);
		list.Add(GetTagMarkerForEntity("Del", entity));
		try
		{
			DataCacheWrapper.Put(feedCacheEntry.CacheIdentifier, feedCacheEntry, GetCacheTTL(lastDeleted), list, entity.CacheRegionName);
		}
		catch (Exception ex)
		{
			if (ex is SPDistributedCacheRegionNotFoundException)
			{
				ULS.SendTraceTag(1074253u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.AddDeletionMarker() - Region not found, so no need to remove");
				return true;
			}
			ULS.SendTraceTag(1074254u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.AddDeletionMarker() - Unexpected exception while trying to add deletion marker: {0}", ex);
			throw;
		}
		return true;
	}

	internal bool RemoveEntityFeed(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entity.HasNoHomeGeo)
		{
			return false;
		}
		bool flag = true;
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.RemoveEntityFeed", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Duration))
		{
			try
			{
				Microsoft.Office.Server.FeedCache.LMTEntry lastModifiedTime = GetLastModifiedTime(entity, entity);
				DateTime dateTime = DateTime.UtcNow.Subtract(FeedCacheTTL);
				if (entity.UseUniqueRegion)
				{
					flag &= DataCacheWrapper.RemoveRegion(entity.CacheRegionName);
				}
				else
				{
					List<string> tagsBetweenDateTime = GetTagsBetweenDateTime(dateTime, DateTime.UtcNow, entity);
					Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection feedCacheEntryCollection = new Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection();
					GetLocalFeed(feedCacheEntryCollection, entity, lastModifiedTime, tagsBetweenDateTime);
					foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntry item in feedCacheEntryCollection)
					{
						RemoveFeedEntry(entity, item, addDeletionMarker: false);
					}
				}
				if (lastModifiedTime != null)
				{
					lastModifiedTime.ActivityBitmask = 0uL;
					if (lastModifiedTime.RemoteQueryUtcTime.HasValue)
					{
						lastModifiedTime.RemoteQueryUtcTime = dateTime;
					}
					PutInLMTRegion(entity.CacheIdentifier, lastModifiedTime, GetCacheLMTTTL(lastModifiedTime.LastModifiedUtcTime), null);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1382426u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.RemoveEntityFeed() - Unexpected exception while trying to remove the region: {0}", ex);
				throw;
			}
		}
		return flag;
	}

	private Microsoft.Office.Server.FeedCache.LMTEntry PerformEntityCleanup(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.LMTEntry lmtEntry, TimeSpan cacheTTL, out DateTime earliestEntryUtcTime, out bool anotherCleanupInProgress)
	{
		checked
		{
			using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.PerformEntityCleanup", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_EntityCleanup_Duration);
			ULS.SendTraceTag(2363726u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.PerformEntityCleanup() - Entity cleanup started for entity: {0}", entity.CacheIdentifier);
			sPMicroblogUsageMonitoredScope.TelemetryEntry.EntityCleanupHappened = true;
			earliestEntryUtcTime = DateTime.MinValue;
			anotherCleanupInProgress = false;
			SPDataCacheLockHandle lockHandle = null;
			Microsoft.Office.Server.FeedCache.LMTEntry lastModifiedTimeAndLock = GetLastModifiedTimeAndLock(entity, EntityCleanupLockDuration, out lockHandle);
			if (lastModifiedTimeAndLock == null || lockHandle == null)
			{
				ULS.SendTraceTag(2381066u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.PerformEntityCleanup() - Another thread or machine is performing entity cleanup for this entity");
				anotherCleanupInProgress = true;
				return lmtEntry;
			}
			ULS.SendTraceTag(2381067u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.PerformEntityCleanup() - Got LMTEntry lock. Proceeding with cleanup.");
			DateTime beginUtcDateTime = DateTime.UtcNow.Subtract(FeedCacheTTL);
			List<string> tagsBetweenDateTime = GetTagsBetweenDateTime(beginUtcDateTime, DateTime.UtcNow, entity);
			Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection feedCacheEntryCollection = new Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection();
			GetLocalFeed(feedCacheEntryCollection, entity, lmtEntry, tagsBetweenDateTime);
			ushort num = 0;
			ushort num2 = 0;
			long ticksForDateTime = GetTicksForDateTime(lmtEntry.LastModifiedUtcTime);
			ulong num3 = 1uL;
			ulong num4 = 0uL;
			int num5 = FeedCacheObjectCountLimit - FeedCacheRoomForGrowth;
			foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntry item in feedCacheEntryCollection)
			{
				num = (ushort)unchecked((int)checked(unchecked((uint)num) + 1u));
				if (num <= num5)
				{
					long ticksForDateTime2 = GetTicksForDateTime(item.EntryModifiedUtcTime);
					int num6 = (int)unchecked(checked(ticksForDateTime - ticksForDateTime2) / Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.NumTicksPerBucket) + 1;
					if (num6 < 64)
					{
						num3 |= unchecked((ulong)(1L << num6));
					}
					if (num == num5)
					{
						num2 = num;
						earliestEntryUtcTime = item.EntryModifiedUtcTime;
					}
				}
				else
				{
					RemoveFeedEntry(entity, item, addDeletionMarker: false);
					num4++;
				}
			}
			lastModifiedTimeAndLock.EntryCount = num2;
			lastModifiedTimeAndLock.ActivityBitmask = num3;
			ULS.SendTraceTag(2363729u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.PerformEntityCleanup() - Entity cleanup finished. Removed {0} entries. New count: {1}, BitMask: {2:X}, RemoteQueryTime: {3}, LMT: {4}", num4, num2, num3, lastModifiedTimeAndLock.RemoteQueryUtcTime.HasValue ? lastModifiedTimeAndLock.RemoteQueryUtcTime.Value.ToString() : "null", lastModifiedTimeAndLock.LastModifiedUtcTime);
			PutLMTEntryAndUnLock(entity.CacheIdentifier, lastModifiedTimeAndLock, cacheTTL, lockHandle);
			return lastModifiedTimeAndLock;
		}
	}

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection GetPublishedFeed(Microsoft.Office.Server.FeedCache.FeedCacheEntity viewingEntity, Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, int maxItemsPerEntity, DateTime? newerThan, DateTime? olderThan)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		ULS.SendTraceTag(1074255u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "FeedCacheImplementation.GetPublishedFeed() called");
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.GetPublishedFeed", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetPublished_Duration))
		{
			List<string> list = null;
			bool flag = false;
			bool flag2 = true;
			DateTime dateTime = DateTime.UtcNow.Subtract(FeedCacheTTL);
			DateTime earliestEntryUtcTime = DateTime.UtcNow.Subtract(FeedCacheTTL);
			Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection feedCacheEntryCollection = new Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection(null, null, maxItemsPerEntity, newerThan, olderThan, ResultTimedOut: false);
			Microsoft.Office.Server.FeedCache.LMTEntry lastModifiedTime = GetLastModifiedTime(entity, viewingEntity);
			if (lastModifiedTime == null || lastModifiedTime.LastModifiedUtcTime == DateTime.MinValue)
			{
				flag = true;
				flag2 = false;
			}
			if (lastModifiedTime != null && lastModifiedTime.RemoteQueryUtcTime.HasValue)
			{
				entity.SetIsRemote();
				if (DateTime.UtcNow.Subtract(lastModifiedTime.RemoteQueryUtcTime.Value) > RemoteFarmRepopulationInterval)
				{
					flag = true;
					earliestEntryUtcTime = lastModifiedTime.RemoteQueryUtcTime.Value;
				}
			}
			else if (entity.HasNoHomeGeo || !IsLocal(entity))
			{
				flag = true;
			}
			else if (!string.IsNullOrEmpty(entity.UrlAuthority) && !s_localURLs.Contains(entity.UrlAuthority))
			{
				flag = true;
			}
			if (flag2)
			{
				if (olderThan.HasValue)
				{
					DateTime lastModifiedUtcTime = lastModifiedTime.LastModifiedUtcTime;
					DateTime? dateTime2 = olderThan;
					if (!(lastModifiedUtcTime < dateTime2))
					{
						goto IL_0184;
					}
				}
				olderThan = lastModifiedTime.LastModifiedUtcTime.AddMilliseconds(1.0);
				goto IL_0184;
			}
			goto IL_01fc;
			IL_0184:
			if (!newerThan.HasValue || dateTime > newerThan.Value)
			{
				newerThan = dateTime;
			}
			list = ((lastModifiedTime.ActivityBitmask == 0) ? GetTagsBetweenDateTime(newerThan.Value, olderThan.Value, entity) : GetActiveTags(lastModifiedTime, newerThan.Value, olderThan.Value, entity, checked(maxItemsPerEntity + 10)));
			if (list != null && list.Count > 0)
			{
				GetLocalFeed(feedCacheEntryCollection, entity, lastModifiedTime, list);
			}
			goto IL_01fc;
			IL_01fc:
			if (flag)
			{
				Microsoft.Office.Server.FeedCache.MissingRemoteEntities missingRemoteEntities = new Microsoft.Office.Server.FeedCache.MissingRemoteEntities(UPA, entity, maxItemsPerEntity, earliestEntryUtcTime);
				missingRemoteEntities.Add(entity);
				GetRemoteFeeds(feedCacheEntryCollection, missingRemoteEntities, TimeSpan.MaxValue);
			}
			return feedCacheEntryCollection;
		}
	}

	private Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection GetLocalFeed(Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection entries, Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.LMTEntry lmtEntry, List<string> tags)
	{
		if (entries == null)
		{
			throw new ArgumentNullException("entries");
		}
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (lmtEntry == null)
		{
			throw new ArgumentNullException("lmtEntry");
		}
		if (tags == null || tags.Count == 0)
		{
			throw new ArgumentNullException("tags");
		}
		ULS.SendTraceTag(1074256u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "private FeedCacheImplementation.GetLocalFeed() called for entity: {0}", entity.CacheIdentifier);
		bool flag = false;
		using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.GetLocalFeed: (single entity)");
		Dictionary<string, object> dictionary = null;
		try
		{
			if (lmtEntry.ActivityBitmask == 0 && lmtEntry.LastModifiedUtcTime != DateTime.MinValue)
			{
				ULS.SendTraceTag(2171524u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetLocalFeed: Need to repopulate since LMTEntry is missing Bitmask");
				flag = true;
			}
			using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("Calling DataCacheWrapper.GetObjectsByAnyTag(tags, region)", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_GetObjectsByAnyTag_Duration))
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCache_GetObjectsByAnyTag_RegionCount = 1;
				sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCache_GetObjectsByAnyTag_MaxTagCount = tags.Count;
				sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCache_GetObjectsByAnyTag_TotalTagCount = tags.Count;
				IEnumerable<KeyValuePair<string, object>> objectsByAnyTag = DataCacheWrapper.GetObjectsByAnyTag(tags, entity.CacheRegionName);
				dictionary = objectsByAnyTag as Dictionary<string, object>;
			}
			if (dictionary != null)
			{
				if (entries.AddRange(entity, dictionary))
				{
					ULS.SendTraceTag(1671448u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetLocalFeed: RelFailMarker found");
					flag = true;
				}
				if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose))
				{
					StringBuilder stringBuilder = new StringBuilder();
					foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntry entry in entries)
					{
						stringBuilder.AppendFormat("Entry: {0}, Entity: {1} ; ", entry.CacheIdentifier, entry.CacheRegionEntity.CacheIdentifier);
					}
					ULS.SendTraceTag(2365318u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "FeedCacheImplementation.GetLocalFeed: Tags requested: {0}; EntryCount: {1}; LMT: {2}, LMT Bitmask: {3:X}", GetAllTagsForULSLog(tags), entries.Count, lmtEntry.LastModifiedUtcTime, lmtEntry.ActivityBitmask);
				}
			}
		}
		catch (Exception ex)
		{
			if (!(ex is SPDistributedCacheRegionNotFoundException))
			{
				ULS.SendTraceTag(1074259u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.GetLocalFeed: Unexpected exception while trying to get published feed: {0}", ex);
				throw;
			}
			ULS.SendTraceTag(1074258u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetLocalFeed: Entity region missing. Let's recreate and repopulate");
			flag = true;
		}
		if (dictionary == null || dictionary.Count == 0)
		{
			ULS.SendTraceTag(1074261u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetLocalFeed: Found 0 entries - we'll try to repopulate if needed");
			flag = true;
		}
		if (flag)
		{
			List<Microsoft.Office.Server.FeedCache.FeedCacheEntry> list = EnsureAndRepopulateEntityRegion(entity, entity.IsRemote, out lmtEntry, RepopulationType.Force);
			if (list != null)
			{
				entries.AddRange(entity, list);
			}
		}
		return entries;
	}

	private bool GetLocalFeed(Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection feedEntryCollection, List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair> entityTagsPairList, long operationTImeOutTicks, Microsoft.Office.Server.FeedCache.MissingRemoteEntities missingRemoteEntities)
	{
		if (feedEntryCollection == null)
		{
			throw new ArgumentNullException("feedEntryCollection");
		}
		if (entityTagsPairList == null)
		{
			throw new ArgumentNullException("entityTagsPairList");
		}
		checked
		{
			using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.GetLocalFeed (bulk)");
			Dictionary<string, Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair> dictionary = new Dictionary<string, Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair>();
			List<SPDistributedCacheTagsRegionPair> list = new List<SPDistributedCacheTagsRegionPair>();
			foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair entityTagsPair in entityTagsPairList)
			{
				list.Add(entityTagsPair.SPDistributedCacheTagsRegionPair);
				sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCache_GetObjectsByAnyTag_TotalTagCount += entityTagsPair.Tags.Count;
				if (entityTagsPair.Tags.Count > sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCache_GetObjectsByAnyTag_MaxTagCount)
				{
					sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCache_GetObjectsByAnyTag_MaxTagCount = entityTagsPair.Tags.Count;
				}
				if (!dictionary.ContainsKey(entityTagsPair.SPDistributedCacheTagsRegionPair.Identifier))
				{
					dictionary.Add(entityTagsPair.SPDistributedCacheTagsRegionPair.Identifier, entityTagsPair);
				}
			}
			List<SPDistributedCachedObjectsByTagsInRegion> list2 = null;
			using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("Calling DataCacheWrapper.GetObjectsByAnyTag(regionTagsPair)", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_GetObjectsByAnyTag_Duration))
			{
				sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCache_GetObjectsByAnyTag_RegionCount += list.Count;
				IEnumerable<SPDistributedCachedObjectsByTagsInRegion> objectsByAnyTag = DataCacheWrapper.GetObjectsByAnyTag(list);
				list2 = objectsByAnyTag as List<SPDistributedCachedObjectsByTagsInRegion>;
				if (list2 == null)
				{
					return false;
				}
			}
			foreach (SPDistributedCachedObjectsByTagsInRegion item in list2)
			{
				bool flag = false;
				Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair value = null;
				if (!dictionary.TryGetValue(item.Identifier, out value) || value == null)
				{
					ULS.SendTraceTag(1664834u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.GetLocalFeed: Unable to find entity corresponding to a region");
					continue;
				}
				if (value.LMTEntry != null && value.LMTEntry.ActivityBitmask == 0 && value.LMTEntry.LastModifiedUtcTime != DateTime.MinValue)
				{
					flag = true;
				}
				Dictionary<string, object> dictionary2 = item.Results as Dictionary<string, object>;
				if (item.Exception != null)
				{
					if (!(item.Exception is SPDistributedCacheRegionNotFoundException))
					{
						ULS.SendTraceTag(1664836u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.GetLocalFeed: Exception: {0}", item.Exception);
						feedEntryCollection.SetResultIncomplete();
						continue;
					}
					flag = true;
					ULS.SendTraceTag(1664835u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetLocalFeed: Entity region missing");
				}
				else
				{
					if (dictionary2 == null)
					{
						ULS.SendTraceTag(1664837u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "FeedCacheImplementation.GetLocalFeed: entries.Results is null which is not expected");
						feedEntryCollection.SetResultIncomplete();
						continue;
					}
					if (dictionary2.Count == 0)
					{
						flag = true;
						ULS.SendTraceTag(1664838u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetLocalFeed: Found 0 entries, the region is probably missing or was evicted");
					}
					else if (feedEntryCollection.AddRange(value.Entity, dictionary2))
					{
						flag = true;
						ULS.SendTraceTag(1671449u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetLocalFeed: Found RepMarker");
					}
				}
				if (!flag)
				{
					continue;
				}
				if (DateTime.UtcNow.Ticks > operationTImeOutTicks)
				{
					ULS.SendTraceTag(1664839u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetLocalFeed: Timed out trying to get consolidated feed. Results may be incomplete.");
					feedEntryCollection.SetResultTimedOut();
					continue;
				}
				if (value.LMTEntry.RemoteQueryUtcTime.HasValue)
				{
					value.Entity.SetIsRemote();
					missingRemoteEntities?.Add(value.Entity);
					continue;
				}
				Microsoft.Office.Server.FeedCache.LMTEntry lmtEntry = null;
				List<Microsoft.Office.Server.FeedCache.FeedCacheEntry> list3 = EnsureAndRepopulateEntityRegion(value.Entity, value.Entity.IsRemote, out lmtEntry, RepopulationType.Force);
				if (list3 != null)
				{
					feedEntryCollection.AddRange(value.Entity, list3);
				}
			}
			return true;
		}
	}

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection GetConsolidatedFeed(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities, int maxItemsPerEntity, int maxNumberEntities, int maxTotalItems, TimeSpan timeout, DateTime? newerThan, DateTime? olderThan)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (followedEntities == null)
		{
			throw new ArgumentNullException("followedEntities");
		}
		ULS.SendTraceTag(1074262u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "FeedCacheImplementation.GetConsolidatedFeed() called");
		checked
		{
			using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.GetConsolidatedFeed", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetConsolidated_Duration))
			{
				bool trimLMT = false;
				long ticks = DateTime.UtcNow.Add(timeout).Ticks;
				DateTime value = DateTime.UtcNow.Subtract(RemoteFarmRepopulationInterval);
				DateTime earliestEntryUtcTime = DateTime.UtcNow.Subtract(FeedCacheTTL);
				if (maxNumberEntities > 60)
				{
					maxNumberEntities = 60;
				}
				if (maxNumberEntities > maxTotalItems)
				{
					maxNumberEntities = maxTotalItems;
				}
				bool resultsIncomplete;
				Dictionary<string, object> lastModifiedTimes = GetLastModifiedTimes(followedEntities, out resultsIncomplete, entity);
				List<string> missingLMTEntries = null;
				List<Microsoft.Office.Server.FeedCache.LMTEntry> lMTEntryList = Microsoft.Office.Server.FeedCache.FeedCacheUtils.GetLMTEntryList(lastModifiedTimes, out missingLMTEntries);
				lMTEntryList.Sort(new Microsoft.Office.Server.FeedCache.LMTEntry.SortDescending());
				if (maxTotalItems <= maxNumberEntities && followedEntities.Count >= maxNumberEntities)
				{
					trimLMT = true;
				}
				Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection feedCacheEntryCollection = new Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection(null, null, maxItemsPerEntity, newerThan, olderThan, ResultTimedOut: false);
				int num = EnsureQueryDateTime(ref newerThan, ref olderThan, earliestEntryUtcTime, trimLMT, maxNumberEntities, lMTEntryList);
				List<long> ticks2 = null;
				if (num > 0)
				{
					ticks2 = GetTicksBetweenDateTime(newerThan.Value, olderThan.Value);
				}
				Microsoft.Office.Server.FeedCache.MissingRemoteEntities missingRemoteEntities = new Microsoft.Office.Server.FeedCache.MissingRemoteEntities(UPA, entity, maxItemsPerEntity, earliestEntryUtcTime);
				List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair> list = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair>();
				Dictionary<string, Microsoft.Office.Server.FeedCache.FeedCacheEntity> entityDictionary = Microsoft.Office.Server.FeedCache.FeedCacheUtils.GetEntityDictionary(followedEntities);
				foreach (string item2 in missingLMTEntries)
				{
					Microsoft.Office.Server.FeedCache.FeedCacheEntity value2 = null;
					if (entityDictionary.TryGetValue(item2, out value2) && value2 != null)
					{
						missingRemoteEntities.Add(value2);
					}
				}
				foreach (Microsoft.Office.Server.FeedCache.LMTEntry item3 in lMTEntryList)
				{
					Microsoft.Office.Server.FeedCache.FeedCacheEntity value3 = null;
					if (!entityDictionary.TryGetValue(item3.AssociatedFeedCacheEntityIdentifier, out value3) || value3 == null)
					{
						continue;
					}
					if (item3 == null)
					{
						missingRemoteEntities.Add(value3);
						continue;
					}
					if (item3.RemoteQueryUtcTime.HasValue)
					{
						value3.SetIsRemote();
						if (item3.RemoteQueryUtcTime < value)
						{
							missingRemoteEntities.Add(value3, item3.RemoteQueryUtcTime.Value);
						}
					}
					else if (value3.HasNoHomeGeo || !IsLocal(value3))
					{
						missingRemoteEntities.Add(value3);
					}
					if (!(item3.LastModifiedUtcTime < newerThan.Value) && num > 0)
					{
						List<string> list2 = null;
						list2 = ((item3.ActivityBitmask == 0) ? GetTagsForTicks(ticks2, value3) : GetActiveTags(item3, newerThan.Value, olderThan.Value, value3, int.MaxValue));
						if (list2 != null && list2.Count > 0)
						{
							num--;
							Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair item = new Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair(value3, list2, item3);
							list.Add(item);
						}
						if (DateTime.UtcNow.Ticks > ticks)
						{
							feedCacheEntryCollection.SetResultTimedOut();
							ULS.SendTraceTag(1074266u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetConsolidatedFeed() - Timed out trying to get consolidated feed. Results may be incomplete.");
							break;
						}
					}
				}
				if (list.Count > 0)
				{
					GetLocalFeed(feedCacheEntryCollection, list, ticks, missingRemoteEntities);
				}
				if (missingRemoteEntities.Count > 0)
				{
					TimeSpan timeout2 = TimeSpan.FromTicks(ticks - DateTime.UtcNow.Ticks);
					GetRemoteFeeds(feedCacheEntryCollection, missingRemoteEntities, timeout2);
				}
				if (resultsIncomplete)
				{
					feedCacheEntryCollection.SetResultIncomplete();
				}
				return feedCacheEntryCollection;
			}
		}
	}

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection GetCategoricalFeed(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities, DateTime? newerThanRequested, DateTime? olderThanRequested, TimeSpan? timeout)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (followedEntities == null)
		{
			throw new ArgumentNullException("followedEntities");
		}
		if (newerThanRequested.HasValue && newerThanRequested > DateTime.UtcNow)
		{
			throw new ArgumentOutOfRangeException("newerThanRequested");
		}
		if (newerThanRequested.HasValue && olderThanRequested.HasValue && newerThanRequested > olderThanRequested)
		{
			throw new ArgumentOutOfRangeException("newerThanRequested");
		}
		ULS.SendTraceTag(1074267u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "FeedCacheImplementation.GetConsolidatedFeed() called");
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.GetCategoricalFeed", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetCategorical_Duration))
		{
			DateTime earliestEntryUtcTime = DateTime.UtcNow.Subtract(FeedCacheTTL);
			Microsoft.Office.Server.FeedCache.MissingRemoteEntities missingRemoteEntities = new Microsoft.Office.Server.FeedCache.MissingRemoteEntities(UPA, entity, 20, earliestEntryUtcTime);
			Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection feedCacheEntryCollection = new Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection(null, null, 100, newerThanRequested, olderThanRequested, ResultTimedOut: false);
			Microsoft.Office.Server.FeedCache.FeedRangeCollection feedRanges = GetFeedRanges(entity, followedEntities, newerThanRequested, olderThanRequested);
			List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair> list = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair>();
			foreach (Microsoft.Office.Server.FeedCache.FeedRange item2 in feedRanges)
			{
				if (item2.Entity.PartitionID != entity.PartitionID)
				{
					ULS.SendTraceTag(2103179u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheManager.GetCategoricalFeed() - Invalid Partition ID: {0}", item2.Entity.PartitionID);
					throw new InvalidOperationException();
				}
				List<string> tagsForTicks = GetTagsForTicks(item2.Ticks, item2.Entity);
				Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair item = new Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair(item2.Entity, tagsForTicks, item2.LMTntry);
				list.Add(item);
				if (list.Count >= 60)
				{
					GetLocalFeed(feedCacheEntryCollection, list, TimeSpan.MaxValue.Ticks, missingRemoteEntities);
					list.Clear();
				}
			}
			if (list.Count > 0)
			{
				GetLocalFeed(feedCacheEntryCollection, list, TimeSpan.MaxValue.Ticks, missingRemoteEntities);
				list.Clear();
			}
			if (missingRemoteEntities.Count > 0)
			{
				GetRemoteFeeds(feedCacheEntryCollection, missingRemoteEntities, TimeSpan.FromMilliseconds(20.0));
			}
			return feedCacheEntryCollection;
		}
	}

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection GetEntries(List<Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection> listEntryIdentifiersCollection)
	{
		if (listEntryIdentifiersCollection == null || listEntryIdentifiersCollection.Count <= 0)
		{
			throw new ArgumentNullException("listEntryIdentifiersCollection");
		}
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.GetEntries", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_GetEntries_Duration))
		{
			Guid partitionID = listEntryIdentifiersCollection[0].Entity.PartitionID;
			Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection feedCacheEntryCollection = new Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection();
			DateTime earliestEntryUtcTime = DateTime.UtcNow.Subtract(FeedCacheTTL);
			Microsoft.Office.Server.FeedCache.MissingRemoteEntities missingRemoteEntities = new Microsoft.Office.Server.FeedCache.MissingRemoteEntities(UPA, listEntryIdentifiersCollection[0].Entity, 20, earliestEntryUtcTime);
			foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection item in listEntryIdentifiersCollection)
			{
				if (item.Entity == null || item.EntryIdentifiers == null || item.EntryIdentifiers.Count == 0)
				{
					ULS.SendTraceTag(1110099u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.GetEntries() - Invalid FeedCacheEntryIdentifierCollection");
					continue;
				}
				if (partitionID != item.Entity.PartitionID)
				{
					ULS.SendTraceTag(2214048u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "FeedCacheImplementation.GetEntries() - Invalid X-Tenant query");
					throw new InvalidOperationException();
				}
				List<string> list = item.EntryIdentifiers;
				if (!item.Entity.UseUniqueRegion)
				{
					list = new List<string>();
					foreach (string entryIdentifier in item.EntryIdentifiers)
					{
						list.Add(Microsoft.Office.Server.FeedCache.FeedCacheEntry.GetCacheIdentifier(item.Entity, entryIdentifier));
					}
				}
				GetEntries(feedCacheEntryCollection, item.Entity, list, missingRemoteEntities);
			}
			if (missingRemoteEntities.Count > 0)
			{
				GetRemoteFeeds(feedCacheEntryCollection, missingRemoteEntities, TimeSpan.FromMilliseconds(20.0));
			}
			return feedCacheEntryCollection;
		}
	}

	private Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection GetEntries(Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection entries, Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, List<string> keys, Microsoft.Office.Server.FeedCache.MissingRemoteEntities missingRemoteEntities)
	{
		if (entries == null)
		{
			throw new ArgumentNullException("entries");
		}
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		Dictionary<string, object> dictionary = null;
		bool flag = false;
		try
		{
			if (Microsoft.Office.Server.FeedCache.FeedCacheRepopulation.DoesEntityRepopulationCallbackExist(entity.EntityType))
			{
				string cacheIdentifier = Microsoft.Office.Server.FeedCache.FeedCacheEntry.GetCacheIdentifier(entity, "Rep");
				keys.Add(cacheIdentifier);
			}
			if (DataCacheWrapper.BulkGet(keys, entity.CacheRegionName) is Dictionary<string, object> dictionary2)
			{
				if (dictionary2.Count == 0)
				{
					ULS.SendTraceTag(1110100u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetEntries() Found 0 entries - entity region may be missing");
					flag = true;
				}
				else if (entries.AddRange(entity, dictionary2))
				{
					ULS.SendTraceTag(1671450u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetEntries() returned that we need repopulation");
					flag = true;
				}
			}
		}
		catch (Exception ex)
		{
			if (!(ex is SPDistributedCacheRegionNotFoundException))
			{
				ULS.SendTraceTag(1110102u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.GetEntries() - Unexpected exception while trying to get entity posts: {0}", ex);
				throw;
			}
			ULS.SendTraceTag(1110101u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetEntries() - Entity region missing. Let's recreate and repopulate and try again");
			flag = true;
		}
		if (flag)
		{
			try
			{
				DateTime value = DateTime.UtcNow.Subtract(RemoteFarmRepopulationInterval);
				Microsoft.Office.Server.FeedCache.LMTEntry lmtEntry = GetLastModifiedTime(entity, entity);
				if (lmtEntry == null)
				{
					if (missingRemoteEntities.Add(entity))
					{
						entity.SetIsRemote();
					}
				}
				else if (lmtEntry.RemoteQueryUtcTime.HasValue)
				{
					entity.SetIsRemote();
					if (lmtEntry.RemoteQueryUtcTime < value)
					{
						missingRemoteEntities.Add(entity, lmtEntry.RemoteQueryUtcTime.Value);
					}
				}
				List<Microsoft.Office.Server.FeedCache.FeedCacheEntry> list = EnsureAndRepopulateEntityRegion(entity, entity.IsRemote, out lmtEntry, RepopulationType.Force);
				if (list != null)
				{
					foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntry item in list)
					{
						if (keys.Contains(item.CacheIdentifier))
						{
							entries.Add(entity, item);
						}
					}
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1382428u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.GetEntries() - Unexpected exception while trying to get entity posts even after recreating and repopulating LMT: {0}", ex2);
				throw;
			}
		}
		return entries;
	}

	internal bool NewEntityFollower(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entity.EntityType == Microsoft.Office.Server.FeedCache.FeedCacheEntityType.User)
		{
			throw new ArgumentException(string.Empty, "entity");
		}
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.NewEntityFollower", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Duration))
		{
			SPDataCacheItemVersion cacheItemVersion = null;
			EnsureAndRepopulateLMTRegion();
			object serializedObject = null;
			try
			{
				serializedObject = LMTCacheWrapper.GetObject(entity.CacheIdentifier, out cacheItemVersion, LastModifiedTimeRegionName);
			}
			catch (SPDistributedCacheException ex)
			{
				ULS.SendTraceTag(1382429u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.NewEntityFollower() - Neglecting the exception while trying to trying to retrieve existing LMT entry: {0}", ex);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1382430u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.NewEntityFollower() - Unexpected exception while trying to retrieve existing LMT entry: {0}", ex2);
				throw;
			}
			Microsoft.Office.Server.FeedCache.LMTEntry lMTEntry = Microsoft.Office.Server.FeedCache.LMTEntry.TryDeserialize(serializedObject);
			if (lMTEntry == null)
			{
				lMTEntry = new Microsoft.Office.Server.FeedCache.LMTEntry(DateTime.MinValue);
			}
			try
			{
				PutInLMTRegion(entity.CacheIdentifier, lMTEntry, GetCacheLMTTTL(DateTime.UtcNow), cacheItemVersion);
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(1382431u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.NewEntityFollower() - Unexpected exception while trying to add a new LMT entry: {0}", ex3);
				throw;
			}
			return true;
		}
	}

	internal bool IsEntityActivelyFollowed(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entity.EntityType == Microsoft.Office.Server.FeedCache.FeedCacheEntityType.User)
		{
			throw new ArgumentException(string.Empty, "entity");
		}
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.IsEntityActivelyFollowed", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Duration))
		{
			try
			{
				SPDataCacheItemVersion cacheItemVersion = null;
				object obj = LMTCacheWrapper.GetObject(entity.CacheIdentifier, out cacheItemVersion, LastModifiedTimeRegionName);
				return obj != null;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1382432u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.IsEntityActivelyFollowed() - Unexpected exception while trying to check LMT for followed entity: {0}", ex);
				throw;
			}
		}
	}

	internal bool RefreshFollowedEntities(List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities)
	{
		if (followedEntities == null || followedEntities.Count < 1)
		{
			throw new ArgumentNullException("followedEntities");
		}
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.RefreshFollowedEntities", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Duration))
		{
			bool resultsIncomplete;
			Dictionary<string, object> lastModifiedTimes = GetLastModifiedTimes(followedEntities, out resultsIncomplete, followedEntities[0]);
			foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntity followedEntity in followedEntities)
			{
				if (followedEntity.EntityType != Microsoft.Office.Server.FeedCache.FeedCacheEntityType.User)
				{
					object value = null;
					lastModifiedTimes.TryGetValue(followedEntity.CacheIdentifier, out value);
					Microsoft.Office.Server.FeedCache.LMTEntry lMTEntry = Microsoft.Office.Server.FeedCache.LMTEntry.TryDeserialize(value);
					if (lMTEntry == null)
					{
						lMTEntry = new Microsoft.Office.Server.FeedCache.LMTEntry(DateTime.MinValue);
					}
					PutInLMTRegion(followedEntity.CacheIdentifier, lMTEntry, GetCacheLMTTTL(DateTime.UtcNow), null);
				}
			}
			return true;
		}
	}

	internal bool RemoveInternalRegions()
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.RemoveInternalRegions", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Duration))
		{
			bool flag = LMTCacheWrapper.RemoveRegion(LastModifiedTimeRegionName);
			string[] predefinedRegionNames = Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.PredefinedRegionNames;
			foreach (string regionName in predefinedRegionNames)
			{
				flag &= DataCacheWrapper.RemoveRegion(regionName);
			}
			return flag;
		}
	}

	internal bool BulkLMTUpdate(Guid callerID, List<KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry>> lastModifiedTimes)
	{
		if (lastModifiedTimes == null)
		{
			throw new ArgumentNullException("lastModifiedTimes");
		}
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.BulkLMTUpdate", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Duration))
		{
			try
			{
				foreach (KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry> lastModifiedTime in lastModifiedTimes)
				{
					PutInLMTRegion(lastModifiedTime.Key.CacheIdentifier, lastModifiedTime.Value, GetCacheLMTTTL(lastModifiedTime.Value.LastModifiedUtcTime), null);
					AddToLocalUrls(lastModifiedTime.Key);
				}
				LMTCacheWrapper.Put(callerID.ToString("N"), new Microsoft.Office.Server.FeedCache.LMTEntry(DateTime.UtcNow).Serialze(), Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.ConfigTTLTimeSpan, LastModifiedTimeRegionName);
			}
			catch (Exception ex)
			{
				if (!(ex is SPDistributedCacheRegionNotFoundException))
				{
					ULS.SendTraceTag(1382433u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.BulkLMTUpdate() - Unexpected exception while trying to update LMT in bulk: {0}", ex);
					throw;
				}
				ULS.SendTraceTag(1074271u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.BulkLMTUpdate() - LMT region missing");
				EnsureAndRepopulateLMTRegion();
				try
				{
					foreach (KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry> lastModifiedTime2 in lastModifiedTimes)
					{
						PutInLMTRegion(lastModifiedTime2.Key.CacheIdentifier, lastModifiedTime2.Value, GetCacheLMTTTL(lastModifiedTime2.Value.LastModifiedUtcTime), null);
					}
					DataCacheWrapper.Put(callerID.ToString("N"), new Microsoft.Office.Server.FeedCache.LMTEntry(DateTime.UtcNow).Serialze(), Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.ConfigTTLTimeSpan, LastModifiedTimeRegionName);
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(2103180u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.BulkLMTUpdate() - Unexpected exception while trying to update LMT in bulk: {0}", ex2);
					throw;
				}
			}
			return true;
		}
	}

	internal bool AddFeedEntriesForRepop(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection entries, DateTime? lastDeleted)
	{
		Microsoft.Office.Server.FeedCache.LMTEntry lmtEntry = null;
		List<Microsoft.Office.Server.FeedCache.FeedCacheEntry> entriesOfThisEntity = null;
		return AddFeedEntriesForRepop(entity, entries, lastDeleted, out lmtEntry, out entriesOfThisEntity);
	}

	private bool AddFeedEntriesForRepop(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection entries, DateTime? lastDeleted, out Microsoft.Office.Server.FeedCache.LMTEntry lmtEntry, out List<Microsoft.Office.Server.FeedCache.FeedCacheEntry> entriesOfThisEntity, bool isRemote = false)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entries == null)
		{
			throw new ArgumentNullException("entries");
		}
		checked
		{
			using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.AddFeedEntriesForRepop", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Duration))
			{
				ULS.SendTraceTag(1074268u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.AddFeedEntriesForRepop() called");
				bool flag = true;
				entriesOfThisEntity = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntry>();
				foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntry entry in entries)
				{
					if (entry.CacheRegionEntity.Equals(entity))
					{
						entriesOfThisEntity.Add(entry);
					}
					else
					{
						flag &= AddFeedEntryInternal(entry.CacheRegionEntity, entry);
					}
				}
				ULS.SendTraceTag(2168212u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.RepopulateEntity() - Got {0} total entries and {1} entries for this entity", entries.Count, entriesOfThisEntity.Count);
				lmtEntry = new Microsoft.Office.Server.FeedCache.LMTEntry(DateTime.MinValue);
				long num = 0L;
				if (entriesOfThisEntity.Count <= 0)
				{
					return flag;
				}
				List<Microsoft.Office.Server.UserProfiles.Cache.UserData> miniUserProfilesForRepopulationBulkAddEntry = Microsoft.Office.Server.Microfeed.SPMicrofeedFeedCacheService.GetMiniUserProfilesForRepopulationBulkAddEntry(entity, entriesOfThisEntity);
				bool flag2 = miniUserProfilesForRepopulationBulkAddEntry.Count > 0;
				entriesOfThisEntity.Sort(new Microsoft.Office.Server.FeedCache.FeedCacheEntry.SortDescending());
				if (entriesOfThisEntity.Count >= FeedCacheObjectCountLimit)
				{
					int num2 = FeedCacheObjectCountLimit - FeedCacheRoomForGrowth;
					int num3 = entriesOfThisEntity.Count - num2;
					ULS.SendTraceTag(2363730u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.AddFeedEntriesForRepop() Skipping additional entries. Entry count: {0}, Max allowed: {1}, Skipped: {2}", entriesOfThisEntity.Count, FeedCacheObjectCountLimit, num3);
					entriesOfThisEntity.RemoveRange(num2, num3);
				}
				foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntry item in entriesOfThisEntity)
				{
					if (flag2 && !Microsoft.Office.Server.Microfeed.SPMicrofeedFeedCacheService.ValidateRefEntryForRepopulation(entity, item, miniUserProfilesForRepopulationBulkAddEntry))
					{
						continue;
					}
					if (!PutInEntityRegion(entity, item, GetCacheTTL(item.EntryModifiedUtcTime), isRemote: false, RepopulationType.Never))
					{
						flag = false;
					}
					if (num == 0)
					{
						num = GetTicksForDateTime(item.EntryModifiedUtcTime);
						lmtEntry.LastModifiedUtcTime = item.EntryModifiedUtcTime;
						lmtEntry.ActivityBitmask = 1uL;
						continue;
					}
					long ticksForDateTime = GetTicksForDateTime(item.EntryModifiedUtcTime);
					int num4 = (int)unchecked(checked(num - ticksForDateTime) / Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.NumTicksPerBucket);
					if (num4 < 64)
					{
						lmtEntry.ActivityBitmask |= unchecked((ulong)(1L << num4));
					}
					Microsoft.Office.Server.FeedCache.LMTEntry obj = lmtEntry;
					obj.EntryCount = (ushort)unchecked((int)checked(unchecked((uint)obj.EntryCount) + 1u));
					if (lmtEntry.EntryCount < FeedCacheObjectCountLimit)
					{
						continue;
					}
					break;
				}
				if (lastDeleted.HasValue && lastDeleted.Value.Add(FeedCacheTTL) > DateTime.UtcNow)
				{
					if (!AddDeletionMarker(entity, lastDeleted.Value))
					{
						flag = false;
					}
					long ticksForDateTime2 = GetTicksForDateTime(lastDeleted.Value);
					int num5 = (int)unchecked(checked(num - ticksForDateTime2) / Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.NumTicksPerBucket);
					lmtEntry.ActivityBitmask |= unchecked((ulong)(1L << num5));
				}
				if (!PutInLMTRegion(entity.CacheIdentifier, lmtEntry, GetCacheLMTTTL(lmtEntry.LastModifiedUtcTime), null))
				{
					flag = false;
				}
				ULS.SendTraceTag(1074269u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.AddFeedEntriesForRepop() successfully finised");
				if (!isRemote)
				{
					AddToLocalUrls(entity);
				}
				return flag;
			}
		}
	}

	internal bool IsRepopulationNeeded(Guid callerID)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.IsRepopulationNeeded", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Duration))
		{
			try
			{
				object serializedObject = LMTCacheWrapper.GetObject(callerID.ToString("N"), LastModifiedTimeRegionName);
				Microsoft.Office.Server.FeedCache.LMTEntry lMTEntry = Microsoft.Office.Server.FeedCache.LMTEntry.TryDeserialize(serializedObject);
				return lMTEntry == null || lMTEntry.LastModifiedUtcTime == DateTime.MinValue;
			}
			catch (Exception ex)
			{
				if (ex is SPDistributedCacheRegionNotFoundException)
				{
					ULS.SendTraceTag(1074270u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.IsRepopulationNeeded() - LMT region missing. Ex: {0}", ex);
					EnsureAndRepopulateLMTRegion();
					return true;
				}
				ULS.SendTraceTag(1382434u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.IsRepopulationNeeded() - Unexpected exception while trying to check is repopulation is needed for a given UPA: {0}", ex);
				throw;
			}
		}
	}

	private Dictionary<string, object> GetURLUPAProxyMappings(IEnumerable<string> urls)
	{
		Dictionary<string, object> result = null;
		try
		{
			IEnumerable<KeyValuePair<string, object>> enumerable = null;
			enumerable = LMTCacheWrapper.BulkGet(urls, LastModifiedTimeRegionName);
			result = ((enumerable != null) ? (enumerable as Dictionary<string, object>) : new Dictionary<string, object>());
		}
		catch (Exception ex)
		{
			if (!(ex is SPDistributedCacheRegionNotFoundException))
			{
				ULS.SendTraceTag(1074272u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.GetURLUPAProxyMapping() - Unexpected exception while trying to get URL UPA Mapping: {0}", ex);
				throw;
			}
			ULS.SendTraceTag(2103181u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetURLUPAProxyMapping() - LMT region missing");
			EnsureAndRepopulateLMTRegion();
		}
		return result;
	}

	private bool AddURLUPAMappings(Dictionary<string, Guid> urlUPAMapping)
	{
		foreach (KeyValuePair<string, Guid> item in urlUPAMapping)
		{
			try
			{
				LMTCacheWrapper.Put(item.Key, item.Value, Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.ConfigTTLTimeSpan, LastModifiedTimeRegionName);
			}
			catch (Exception ex)
			{
				if (ex is SPDistributedCacheRegionNotFoundException)
				{
					ULS.SendTraceTag(1074273u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.AddURLUPAMappings() - LMT region missing. Create and retry");
					EnsureAndRepopulateLMTRegion();
					try
					{
						LMTCacheWrapper.Put(item.Key, item.Value, Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.ConfigTTLTimeSpan, LastModifiedTimeRegionName);
					}
					catch (Exception ex2)
					{
						ULS.SendTraceTag(1382435u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.AddURLUPAMappings() - Unexpected exception while trying to add URL-UPA Mapping in LMT region after just recreating the LMT region: {0}", ex2);
						throw;
					}
					continue;
				}
				ULS.SendTraceTag(1074274u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.AddURLUPAMappings() - Unexpected exception while trying to add URL-UPA Mapping in LMT region: {0}", ex);
				throw;
			}
		}
		return true;
	}

	private Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection GetRemoteFeeds(Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection consolidatedEntries, Microsoft.Office.Server.FeedCache.MissingRemoteEntities missingRemoteEntities, TimeSpan timeout)
	{
		if (missingRemoteEntities == null)
		{
			throw new ArgumentNullException("missingRemoteEntities");
		}
		using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.GetRemoteFeeds");
		try
		{
			if (!missingRemoteEntities.CanMakeCrossGeoCall || missingRemoteEntities.Count == 0)
			{
				return consolidatedEntries;
			}
			ULS.SendTraceTag(2187728u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "GetRemoteFeeds: A remote call is probably needed.");
			Dictionary<string, object> uRLUPAProxyMappings = GetURLUPAProxyMappings(missingRemoteEntities.MissingEntityURLs);
			Dictionary<Guid, List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair>> dictionary = new Dictionary<Guid, List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair>>();
			List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair> list = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair>();
			foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair missingEntity in missingRemoteEntities.MissingEntities)
			{
				object value = null;
				if (!missingEntity.Entity.HasNoHomeGeo && !string.IsNullOrEmpty(missingEntity.Entity.UrlAuthority))
				{
					if (IsLocal(missingEntity.Entity))
					{
						continue;
					}
					if (uRLUPAProxyMappings.TryGetValue(missingEntity.Entity.UrlAuthority, out value) && value != null)
					{
						Guid key = (Guid)value;
						List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair> value2 = null;
						if (!dictionary.TryGetValue(key, out value2))
						{
							value2 = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair>();
							dictionary.Add(key, value2);
						}
						value2.Add(missingEntity);
						missingEntity.Entity.SetIsRemote();
						continue;
					}
				}
				list.Add(missingEntity);
			}
			Microsoft.Office.Server.Administration.UserProfileServiceProxy serviceProxy = Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy;
			if (serviceProxy == null)
			{
				ULS.SendTraceTag(1594586u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "GetRemoteFeeds: serviceProxy is NULL. We can't proceed with the remote call");
				return consolidatedEntries;
			}
			List<Guid> list2 = new List<Guid>();
			foreach (KeyValuePair<Guid, List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair>> item in dictionary)
			{
				Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = serviceProxy.ApplicationProxies[item.Key];
				if (userProfileApplicationProxy == null || userProfileApplicationProxy.AppID == UPA.Id)
				{
					list.AddRange(item.Value);
					list2.Add(item.Key);
				}
			}
			foreach (Guid item2 in list2)
			{
				ULS.SendTraceTag(1594587u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "GetRemoteFeeds: Missing proxy with ID: {0}. Removing from list of known proxies", item2);
				dictionary.Remove(item2);
			}
			List<Microsoft.Office.Server.FeedCache.ThreadProcParamsGetRemoteFeeds> list3 = new List<Microsoft.Office.Server.FeedCache.ThreadProcParamsGetRemoteFeeds>();
			foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxy applicationProxy in serviceProxy.ApplicationProxies)
			{
				if (applicationProxy.AppID == UPA.Id || !Microsoft.Office.Server.FeedCache.FeedCacheUtils.IsSupportedRemoteFarm(applicationProxy))
				{
					continue;
				}
				List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair> list4 = null;
				if (dictionary.ContainsKey(applicationProxy.Id))
				{
					list4 = dictionary[applicationProxy.Id];
					list4.AddRange(list);
				}
				else
				{
					list4 = list;
				}
				if (list4.Count != 0)
				{
					Microsoft.Office.Server.FeedCache.ThreadProcParamsGetRemoteFeeds threadProcParamsGetRemoteFeeds = new Microsoft.Office.Server.FeedCache.ThreadProcParamsGetRemoteFeeds();
					threadProcParamsGetRemoteFeeds.ClientId = UPA.Id;
					threadProcParamsGetRemoteFeeds.FeedCache = this;
					threadProcParamsGetRemoteFeeds.UserProfileApplicationProxy = applicationProxy;
					threadProcParamsGetRemoteFeeds.RemoteEntries = new Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection();
					threadProcParamsGetRemoteFeeds.RequestingEntity = missingRemoteEntities.RequestingEntity;
					threadProcParamsGetRemoteFeeds.EntityListForProxy = list4;
					threadProcParamsGetRemoteFeeds.UrlUPAMapping = uRLUPAProxyMappings;
					threadProcParamsGetRemoteFeeds.MaxItemsPerEntity = missingRemoteEntities.MaxItemsPerEntity;
					threadProcParamsGetRemoteFeeds.ULSCorrelationId = ULS.CorrelationGet();
					threadProcParamsGetRemoteFeeds.Event = new ManualResetEvent(initialState: false);
					Microsoft.Office.Server.FeedCache.ThreadProcParamsGetRemoteFeeds threadProcParamsGetRemoteFeeds2 = threadProcParamsGetRemoteFeeds;
					sPMicroblogUsageMonitoredScope.TelemetryEntry.CrossGeoCallMade = true;
					if (Microsoft.Office.Server.FeedCache.FeedCacheAsyncHelper.GetRemoteFeedsInternalBegin(threadProcParamsGetRemoteFeeds2))
					{
						list3.Add(threadProcParamsGetRemoteFeeds2);
					}
				}
			}
			if (list3 != null && list3.Count > 0 && !Microsoft.Office.Server.FeedCache.FeedCacheAsyncHelper.GetRemoteFeedsInternalEnd(list3, consolidatedEntries, timeout))
			{
				consolidatedEntries.SetResultTimedOut();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2159185u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "FeedCacheImplementation.GetRemoteFeeds: Fatal exception while trying to query remote geos. Ex: {0}", ex);
		}
		return consolidatedEntries;
	}

	internal static void GetRemoteFeedsThreaded(object threadParams)
	{
		if (!(threadParams is Microsoft.Office.Server.FeedCache.ThreadProcParamsGetRemoteFeeds threadProcParamsGetRemoteFeeds))
		{
			ULS.SendTraceTag(1664266u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "GetRemoteFeedsThreaded: Method called with invalid input");
			throw new ArgumentNullException("threadParams");
		}
		try
		{
			ULS.CorrelationStart(threadProcParamsGetRemoteFeeds.ULSCorrelationId);
			ULS.SendTraceTag(2159186u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "GetRemoteFeedsThreaded: A threaded call to another UPA {0} started", threadProcParamsGetRemoteFeeds.UserProfileApplicationProxy.AppID);
			using Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient feedCacheServiceClient = threadProcParamsGetRemoteFeeds.UserProfileApplicationProxy.GetFeedCacheServiceClient();
			ULS.PerfmonIncrement(PCID.CrossGeoCalls_Total, 1L);
			Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection feeds = feedCacheServiceClient.GetFeeds(threadProcParamsGetRemoteFeeds.ClientId, threadProcParamsGetRemoteFeeds.RequestingEntity, threadProcParamsGetRemoteFeeds.EntityListForProxy, threadProcParamsGetRemoteFeeds.MaxItemsPerEntity);
			if (feeds.ResultIncomplete || feeds.ResultTimedOut)
			{
				ULS.SendTraceTag(1074304u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "GetRemoteFeedsThreaded: Call to another UPA {0} was incomplete or timed out", threadProcParamsGetRemoteFeeds.UserProfileApplicationProxy.AppID);
				ULS.PerfmonIncrement(PCID.CrossGeoErrors_Total, 1L);
			}
			if (feeds.LastDeleted != null)
			{
				ULS.SendTraceTag(2466655u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "GetRemoteFeedsThreaded: Received {0} deletion markers from remote farm", feeds.LastDeleted.Count);
				foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair item in feeds.LastDeleted)
				{
					ULS.SendTraceTag(2466656u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "GetRemoteFeedsThreaded: Removing existing feeds for {0}", item.Entity.CacheIdentifier);
					threadProcParamsGetRemoteFeeds.FeedCache.RemoveEntityFeed(item.Entity);
				}
			}
			Dictionary<string, Guid> dictionary = new Dictionary<string, Guid>();
			List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> list = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntity>();
			ULS.SendTraceTag(2466657u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "GetRemoteFeedsThreaded: Received {0} entries from remote farm", feeds.Count);
			foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntry item2 in feeds)
			{
				if (item2 == null)
				{
					continue;
				}
				Microsoft.Office.Server.FeedCache.FeedCacheEntity cacheRegionEntity = item2.CacheRegionEntity;
				if (cacheRegionEntity == null)
				{
					continue;
				}
				if (item2.EntryIdentifier.Equals("Empty"))
				{
					Microsoft.Office.Server.FeedCache.LMTEntry lMTEntry = threadProcParamsGetRemoteFeeds.FeedCache.GetLastModifiedTime(cacheRegionEntity, threadProcParamsGetRemoteFeeds.RequestingEntity);
					if (lMTEntry == null)
					{
						lMTEntry = new Microsoft.Office.Server.FeedCache.LMTEntry(DateTime.MinValue, item2.EntryModifiedUtcTime);
					}
					else
					{
						lMTEntry.RemoteQueryUtcTime = item2.EntryModifiedUtcTime;
					}
					threadProcParamsGetRemoteFeeds.FeedCache.PutInLMTRegion(cacheRegionEntity.CacheIdentifier, lMTEntry, threadProcParamsGetRemoteFeeds.FeedCache.FeedCacheLMTTTL, null);
					if (Microsoft.Office.Server.FeedCache.FeedCacheRepopulation.DoesEntityRepopulationCallbackExist(cacheRegionEntity.EntityType) && !list.Contains(cacheRegionEntity))
					{
						list.Add(cacheRegionEntity);
					}
				}
				else
				{
					if (!cacheRegionEntity.HasNoHomeGeo && !threadProcParamsGetRemoteFeeds.UrlUPAMapping.ContainsKey(cacheRegionEntity.UrlAuthority) && !dictionary.ContainsKey(cacheRegionEntity.UrlAuthority))
					{
						dictionary.Add(cacheRegionEntity.UrlAuthority, threadProcParamsGetRemoteFeeds.UserProfileApplicationProxy.Id);
					}
					threadProcParamsGetRemoteFeeds.FeedCache.AddFeedEntryInternal(cacheRegionEntity, item2, isRemote: true);
					if (Microsoft.Office.Server.FeedCache.FeedCacheRepopulation.DoesEntityRepopulationCallbackExist(cacheRegionEntity.EntityType) && !list.Contains(cacheRegionEntity))
					{
						list.Add(cacheRegionEntity);
					}
				}
			}
			foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntity item3 in list)
			{
				threadProcParamsGetRemoteFeeds.FeedCache.EnsureCacheRegion(item3.CacheRegionName);
				threadProcParamsGetRemoteFeeds.FeedCache.UpdateRepMarker(item3, failed: false);
			}
			if (dictionary.Count > 0)
			{
				threadProcParamsGetRemoteFeeds.FeedCache.AddURLUPAMappings(dictionary);
			}
			threadProcParamsGetRemoteFeeds.RemoteEntries.AddRange(feeds);
		}
		catch (Exception ex)
		{
			ULS.PerfmonIncrement(PCID.CrossGeoErrors_Total, 1L);
			ULS.SendTraceTag(1664267u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "GetRemoteFeedsThreaded: Call to another UPA {0} errored out. Ex: {1}", threadProcParamsGetRemoteFeeds.UserProfileApplicationProxy.AppID, ex);
			threadProcParamsGetRemoteFeeds.Exception = ex;
		}
		finally
		{
			ULS.SendTraceTag(2159190u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "GetRemoteFeedsThreaded: A threaded call to another UPA {0} ended", threadProcParamsGetRemoteFeeds.UserProfileApplicationProxy.AppID);
			threadProcParamsGetRemoteFeeds.Event.Set();
			ULS.CorrelationEnd();
		}
	}

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection GetFeeds(Guid callerID, Microsoft.Office.Server.FeedCache.FeedCacheEntity requestingEntity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair> entityNewerThanPair, int maxItemsPerEntity)
	{
		if (requestingEntity == null)
		{
			throw new ArgumentNullException("requestingEntity");
		}
		if (entityNewerThanPair == null || entityNewerThanPair.Count <= 0)
		{
			throw new ArgumentNullException("entityNewerThanPair");
		}
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.GetFeeds", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Duration))
		{
			List<string> list = null;
			bool resultsIncomplete = false;
			long ticks = DateTime.UtcNow.AddSeconds(10.0).Ticks;
			List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair> list2 = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair>();
			DateTime dateTime = DateTime.UtcNow.Subtract(FeedCacheTTL);
			Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection feedCacheEntryCollection = new Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection(null, null, maxItemsPerEntity, dateTime, null, ResultTimedOut: false);
			feedCacheEntryCollection.SetReturnDeleteMarker();
			List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> entityList = null;
			Dictionary<string, Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair> entityAndTimeDictionary = Microsoft.Office.Server.FeedCache.FeedCacheUtils.GetEntityAndTimeDictionary(entityNewerThanPair, out entityList);
			Dictionary<string, object> lastModifiedTimes = GetLastModifiedTimes(entityList, out resultsIncomplete, requestingEntity);
			List<string> missingLMTEntries = null;
			List<Microsoft.Office.Server.FeedCache.LMTEntry> lMTEntryList = Microsoft.Office.Server.FeedCache.FeedCacheUtils.GetLMTEntryList(lastModifiedTimes, out missingLMTEntries);
			lMTEntryList.Sort(new Microsoft.Office.Server.FeedCache.LMTEntry.SortDescending());
			foreach (Microsoft.Office.Server.FeedCache.LMTEntry item2 in lMTEntryList)
			{
				if (item2 == null || !entityAndTimeDictionary.TryGetValue(item2.AssociatedFeedCacheEntityIdentifier, out var value))
				{
					continue;
				}
				Microsoft.Office.Server.FeedCache.FeedCacheEntity entity = value.Entity;
				DateTime dateTime2 = ((value.DateTime < dateTime) ? dateTime : value.DateTime);
				if (item2.RemoteQueryUtcTime.HasValue && !entity.HasNoHomeGeo)
				{
					entity.SetIsRemote();
					ULS.SendTraceTag(2466658u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "FeedCacheImplementation.GetFeeds() - Skipping remote entity: {0}", entity.CacheIdentifier);
					continue;
				}
				if (item2 != null && item2.LastModifiedUtcTime <= dateTime2)
				{
					Microsoft.Office.Server.FeedCache.FeedCacheEntry entry = new Microsoft.Office.Server.FeedCache.FeedCacheEntry("Empty");
					feedCacheEntryCollection.Add(entity, entry);
					ULS.SendTraceTag(2466659u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "FeedCacheImplementation.GetFeeds() - Adding empty marker for no changes: {0}", entity.CacheIdentifier);
					list = GetTagsBetweenDateTime(dateTime2, DateTime.UtcNow, entity);
				}
				else
				{
					list = GetTagsBetweenDateTime(dateTime2, item2.LastModifiedUtcTime, entity);
				}
				if (list != null && list.Count > 0)
				{
					Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair item = new Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair(entity, list, item2);
					list2.Add(item);
				}
				if (DateTime.UtcNow.Ticks > ticks)
				{
					feedCacheEntryCollection.SetResultTimedOut();
					ULS.SendTraceTag(2159191u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetFeeds() - Timed out trying to get consolidated feed. Results may be incomplete.");
					break;
				}
			}
			if (list2.Count > 0)
			{
				GetLocalFeed(feedCacheEntryCollection, list2, ticks, null);
			}
			if (feedCacheEntryCollection.LastDeleted != null && feedCacheEntryCollection.LastDeleted.Count > 0 && !feedCacheEntryCollection.ResultTimedOut)
			{
				ProcessDeletedEntries(feedCacheEntryCollection, entityAndTimeDictionary, lastModifiedTimes, dateTime, ticks);
			}
			if (resultsIncomplete)
			{
				feedCacheEntryCollection.SetResultIncomplete();
			}
			return feedCacheEntryCollection;
		}
	}

	private Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection ProcessDeletedEntries(Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection consolidatedEntries, Dictionary<string, Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair> followedEntitiesDictionary, Dictionary<string, object> lastModifiedTimesDictionary, DateTime earliestEntryUtcTime, long operationTImeOutTicks)
	{
		ULS.SendTraceTag(2466688u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetFeeds() - Found {0} deletion times - validating", consolidatedEntries.LastDeleted.Count);
		List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair> list = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair>();
		List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair> list2 = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair>();
		List<string> list3 = null;
		foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair item2 in consolidatedEntries.LastDeleted)
		{
			if (item2 == null)
			{
				continue;
			}
			if (item2.Entity == null)
			{
				list2.Add(item2);
				ULS.SendTraceTag(2482714u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "FeedCacheImplementation.GetFeeds() - Invalid deletion marker");
				continue;
			}
			Microsoft.Office.Server.FeedCache.LMTEntry lMTEntry = null;
			object value = null;
			ULS.SendTraceTag(2466689u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "FeedCacheImplementation.GetFeeds() - Deletion marker found for entity: {0}", item2.Entity.CacheIdentifier);
			if (lastModifiedTimesDictionary.TryGetValue(item2.Entity.CacheIdentifier, out value))
			{
				lMTEntry = Microsoft.Office.Server.FeedCache.LMTEntry.TryDeserialize(value);
			}
			if (lMTEntry == null || !followedEntitiesDictionary.TryGetValue(item2.Entity.CacheIdentifier, out var value2))
			{
				list2.Add(item2);
				ULS.SendTraceTag(2482715u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "FeedCacheImplementation.GetFeeds() - Unknown or invalid deletion marker for entity: {0}", item2.Entity.CacheIdentifier);
				continue;
			}
			if (item2.DateTime <= value2.DateTime)
			{
				list2.Add(item2);
				ULS.SendTraceTag(2466690u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "FeedCacheImplementation.GetFeeds() - Deletion marker for entity: {0} is older than requested window. Deletion: {1}; Requested: {2}", item2.Entity.CacheIdentifier, item2.DateTime, value2.DateTime);
				continue;
			}
			ULS.SendTraceTag(2482716u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "FeedCacheImplementation.GetFeeds() - Deletion marker for entity: {0} falls within the requested window. Deletion: {1}; Requested: {2}", item2.Entity.CacheIdentifier, item2.DateTime, value2.DateTime);
			list3 = GetTagsBetweenDateTime(earliestEntryUtcTime, lMTEntry.LastModifiedUtcTime, item2.Entity);
			if (list3 != null && list3.Count > 0)
			{
				Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair item = new Microsoft.Office.Server.FeedCache.FeedCacheEntityTagPair(item2.Entity, list3, lMTEntry);
				list.Add(item);
			}
		}
		if (list2.Count > 0)
		{
			foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair item3 in list2)
			{
				consolidatedEntries.LastDeleted.Remove(item3);
			}
		}
		if (list.Count > 0)
		{
			GetLocalFeed(consolidatedEntries, list, operationTImeOutTicks, null);
		}
		ULS.SendTraceTag(2466692u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetFeeds() - Returning {0} deletion times", consolidatedEntries.LastDeleted.Count);
		return consolidatedEntries;
	}

	internal string ComputeSecureHash(DateTime timeStamp)
	{
		return Microsoft.Office.Server.FeedCache.FeedCacheUtils.ComputeSecureHash(timeStamp, UPA.Secret);
	}

	internal bool ValidateSecureHash(DateTime timeStamp, string secureHash)
	{
		return Microsoft.Office.Server.FeedCache.FeedCacheUtils.ValidateSecureHash(timeStamp, secureHash, UPA.Secret);
	}

	private TimeSpan GetCacheTTL(DateTime entryModifiedTime)
	{
		return entryModifiedTime.Subtract(DateTime.UtcNow).Add(FeedCacheTTL);
	}

	private TimeSpan GetCacheLMTTTL(DateTime entryModifiedTime)
	{
		return entryModifiedTime.Subtract(DateTime.UtcNow).Add(FeedCacheLMTTTL);
	}

	private TimeSpan GetCacheLMTTTL(TimeSpan entryTTL)
	{
		return entryTTL.Add(FeedCacheLMTDeltaTTL);
	}

	private static int EnsureQueryDateTime(ref DateTime? newerThan, ref DateTime? olderThan, DateTime earliestEntryUtcTime, bool trimLMT, int maxNumberEntities, List<Microsoft.Office.Server.FeedCache.LMTEntry> lastModifiedTimes)
	{
		int num = 0;
		int num2 = 0;
		checked
		{
			foreach (Microsoft.Office.Server.FeedCache.LMTEntry lastModifiedTime in lastModifiedTimes)
			{
				if (!olderThan.HasValue || olderThan.Value > DateTime.UtcNow)
				{
					DateTime dateTime = (newerThan.HasValue ? newerThan.Value : DateTime.MinValue);
					if (lastModifiedTime == null || !(lastModifiedTime.LastModifiedUtcTime > dateTime))
					{
						olderThan = DateTime.UtcNow;
						num2 = 0;
						break;
					}
					olderThan = lastModifiedTime.LastModifiedUtcTime.AddMilliseconds(1.0);
				}
				if (!trimLMT)
				{
					num2 = maxNumberEntities;
					break;
				}
				if (lastModifiedTime == null || lastModifiedTime.LastModifiedUtcTime == DateTime.MinValue)
				{
					break;
				}
				num2++;
				DateTime lastModifiedUtcTime = lastModifiedTime.LastModifiedUtcTime;
				DateTime? dateTime2 = olderThan;
				if (lastModifiedUtcTime < dateTime2)
				{
					num++;
				}
				if (num >= maxNumberEntities || num2 >= 60)
				{
					DateTime lastModifiedUtcTime2 = lastModifiedTime.LastModifiedUtcTime;
					DateTime? dateTime3 = olderThan;
					if (lastModifiedUtcTime2 <= dateTime3)
					{
						earliestEntryUtcTime = lastModifiedTime.LastModifiedUtcTime.Subtract(TimeSpan.FromMilliseconds(1.0));
					}
					break;
				}
			}
			if (num2 > 0)
			{
				if (num2 < maxNumberEntities)
				{
					num2 = maxNumberEntities;
				}
				if (num2 > 60)
				{
					num2 = 60;
				}
			}
			if (!newerThan.HasValue || earliestEntryUtcTime > newerThan.Value)
			{
				newerThan = earliestEntryUtcTime;
				if (olderThan < earliestEntryUtcTime)
				{
					olderThan = earliestEntryUtcTime;
					num2 = 0;
				}
			}
			return num2;
		}
	}

	private Dictionary<string, object> GetLastModifiedTimes(List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> entities, out bool resultsIncomplete, Microsoft.Office.Server.FeedCache.FeedCacheEntity requestingEntity)
	{
		resultsIncomplete = false;
		Dictionary<string, object> dictionary = null;
		if (entities == null || entities.Count == 0)
		{
			throw new ArgumentNullException("entities");
		}
		List<string> list = new List<string>();
		foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntity entity in entities)
		{
			if (requestingEntity != null && entity.PartitionID != requestingEntity.PartitionID)
			{
				ULS.SendTraceTag(2103182u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheManager.GetLastModifiedTimes() - Invalid Partition ID: {0}", entity.PartitionID);
				continue;
			}
			list.Add(entity.CacheIdentifier);
			if (list.Count >= 6000)
			{
				break;
			}
		}
		bool flag = false;
		checked
		{
			try
			{
				using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("Calling DataCacheWrapper.BulkGet()", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_LMTQuery_Duration);
				sPMicroblogUsageMonitoredScope.TelemetryEntry.DistributedCache_LMTQuery_Count += list.Count;
				IEnumerable<KeyValuePair<string, object>> enumerable = LMTCacheWrapper.BulkGet(list, LastModifiedTimeRegionName);
				dictionary = enumerable as Dictionary<string, object>;
				if (dictionary == null)
				{
					dictionary = new Dictionary<string, object>();
					foreach (KeyValuePair<string, object> item in enumerable)
					{
						dictionary.Add(item.Key, item.Value);
					}
				}
			}
			catch (Exception ex)
			{
				if (!(ex is SPDistributedCacheRegionNotFoundException))
				{
					ULS.SendTraceTag(1074312u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.GetLastModifiedTimes() - Unexpected exception while trying to get LMT: {0}", ex);
					throw;
				}
				ULS.SendTraceTag(1074311u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetLastModifiedTimes() - LMT region missing. Recreate and retry");
				flag = true;
			}
			if (dictionary.Count == 0 && list.Count > 0)
			{
				flag = true;
			}
			if (flag)
			{
				ULS.SendTraceTag(1074313u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetLastModifiedTimes() - LMT Repopulation is needed, proceed with repopulation");
				EnsureAndRepopulateLMTRegion();
				resultsIncomplete = true;
			}
			return dictionary;
		}
	}

	private Microsoft.Office.Server.FeedCache.LMTEntry GetLastModifiedTime(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntity requestingEntity)
	{
		Microsoft.Office.Server.FeedCache.LMTEntry result = null;
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entity.PartitionID != requestingEntity.PartitionID)
		{
			ULS.SendTraceTag(2381069u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheManager.GetLastModifiedTime() - Invalid Partition ID: {0}", entity.PartitionID);
			throw new InvalidOperationException();
		}
		bool flag = false;
		try
		{
			using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("Calling DataCacheWrapper.Get()", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_LMTQuery_Duration))
			{
				object obj = LMTCacheWrapper.GetObject(entity.CacheIdentifier, LastModifiedTimeRegionName);
				if (obj != null)
				{
					result = Microsoft.Office.Server.FeedCache.LMTEntry.TryDeserialize(obj);
				}
			}
		}
		catch (Exception ex)
		{
			if (ex is SPDistributedCacheKeyNotFoundException)
			{
				ULS.SendTraceTag(2381070u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetLastModifiedTimes() - Key missing, doing nothing now. Returning null.");
			}
			if (!(ex is SPDistributedCacheRegionNotFoundException))
			{
				ULS.SendTraceTag(2381072u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.GetLastModifiedTimes() - Unexpected exception while trying to get LMT: {0}", ex);
				throw;
			}
			ULS.SendTraceTag(2381071u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetLastModifiedTimes() - LMT region missing. Recreate and retry");
			flag = true;
		}
		if (flag)
		{
			ULS.SendTraceTag(2381073u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetLastModifiedTimes() - LMT Repopulation is needed, proceed with repopulation");
			EnsureAndRepopulateLMTRegion();
		}
		return result;
	}

	private Microsoft.Office.Server.FeedCache.LMTEntry GetLastModifiedTimeAndLock(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, TimeSpan lockTimeout, out SPDataCacheLockHandle lockHandle)
	{
		Microsoft.Office.Server.FeedCache.LMTEntry result = null;
		lockHandle = null;
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		try
		{
			using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("Calling DataCacheWrapper.Get()", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.DistributedCache_LMTQuery_Duration))
			{
				object andLock = LMTCacheWrapper.GetAndLock(entity.CacheIdentifier, lockTimeout, out lockHandle, LastModifiedTimeRegionName);
				if (andLock != null)
				{
					result = Microsoft.Office.Server.FeedCache.LMTEntry.TryDeserialize(andLock);
				}
			}
		}
		catch (Exception ex)
		{
			if (ex is SPDistributedCachedObjectAlreadyLockedException)
			{
				ULS.SendTraceTag(2381074u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetLastModifiedTimes() - Object already locked, another thread, process, or server probably has a lock. Returning null.");
			}
			else if (ex is SPDistributedCacheKeyNotFoundException)
			{
				ULS.SendTraceTag(2381075u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetLastModifiedTimes() - Key missing. Returning null.");
			}
			else if (ex is SPDistributedCacheRegionNotFoundException)
			{
				ULS.SendTraceTag(2381076u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.GetLastModifiedTimes() - LMT region missing. Returning null.");
			}
			else
			{
				ULS.SendTraceTag(2381077u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.GetLastModifiedTimes() - Unexpected exception while trying to get LMT: {0}", ex);
			}
			result = null;
		}
		return result;
	}

	private static List<string> ComputeEntryTags(Microsoft.Office.Server.FeedCache.FeedCacheEntry entry, Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		List<string> list = new List<string>();
		list.Add(GetTagForDateTime(entry.EntryModifiedUtcTime, entity));
		return list;
	}

	private static List<long> GetActiveTicks(Microsoft.Office.Server.FeedCache.LMTEntry lmtEntry, DateTime newerThan, DateTime olderThan, int maxTicks)
	{
		if (lmtEntry == null)
		{
			throw new ArgumentNullException("lmtEntry");
		}
		if (lmtEntry.ActivityBitmask == 0)
		{
			return GetTicksBetweenDateTime(newerThan, olderThan);
		}
		List<long> list = new List<long>();
		int num = 0;
		long ticksForDateTime = GetTicksForDateTime(lmtEntry.LastModifiedUtcTime);
		ulong num2 = lmtEntry.ActivityBitmask;
		long ticksForDateTime2 = GetTicksForDateTime(newerThan);
		long ticksForDateTime3 = GetTicksForDateTime(olderThan);
		long num3 = ticksForDateTime;
		checked
		{
			do
			{
				if ((num2 & 1) == 1)
				{
					num3 = ticksForDateTime - Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.NumTicksPerBucket * num;
					if (num3 < ticksForDateTime2)
					{
						break;
					}
					if (num3 <= ticksForDateTime3)
					{
						list.Add(num3);
					}
				}
				num2 >>= 1;
				num++;
			}
			while (list.Count < maxTicks && num2 != 0);
			if (num2 == 0 && list.Count < maxTicks)
			{
				for (num3 = ticksForDateTime - Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.NumTicksPerBucket * 64; num3 >= ticksForDateTime2; num3 -= Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.NumTicksPerBucket)
				{
					list.Add(num3);
				}
			}
			return list;
		}
	}

	private static List<string> GetActiveTags(Microsoft.Office.Server.FeedCache.LMTEntry lmtEntry, DateTime newerThan, DateTime olderThan, Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, int maxTags)
	{
		return GetTagsForTicks(GetActiveTicks(lmtEntry, newerThan, olderThan, maxTags), entity);
	}

	private static string GetTagForDateTime(DateTime utcDateTime, Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		string text = (entity.UseUniqueRegion ? string.Empty : entity.CacheIdentifier);
		return GetTicksForDateTime(utcDateTime).ToString(CultureInfo.InvariantCulture) + text;
	}

	private static List<string> GetTagsForTicks(List<long> ticks, Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		string text = (entity.UseUniqueRegion ? string.Empty : entity.CacheIdentifier);
		List<string> list = new List<string>();
		foreach (long tick in ticks)
		{
			list.Add(tick.ToString(CultureInfo.InvariantCulture) + text);
		}
		if (Microsoft.Office.Server.FeedCache.FeedCacheRepopulation.DoesEntityRepopulationCallbackExist(entity.EntityType))
		{
			list.Add(GetTagMarkerForEntity("Rep", entity));
		}
		list.Add(GetTagMarkerForEntity("Del", entity));
		return list;
	}

	internal static string GetTagMarkerForEntity(string marker, Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		if (entity.UseUniqueRegion)
		{
			return marker;
		}
		return marker + entity.CacheIdentifier;
	}

	private static long GetTicksForDateTime(DateTime utcDateTime)
	{
		checked
		{
			int hour = unchecked(utcDateTime.TimeOfDay.Hours / 2) * 2;
			return new DateTime(utcDateTime.Year, utcDateTime.Month, utcDateTime.Day, hour, 0, 0).Ticks;
		}
	}

	private static List<string> GetTagsBetweenDateTime(DateTime beginUtcDateTime, DateTime endUtcDateTime, Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		return GetTagsForTicks(GetTicksBetweenDateTime(beginUtcDateTime, endUtcDateTime), entity);
	}

	private static List<long> GetTicksBetweenDateTime(DateTime beginUtcDateTime, DateTime endUtcDateTime)
	{
		if (beginUtcDateTime > endUtcDateTime)
		{
			throw new ArgumentOutOfRangeException("beginUtcDateTime");
		}
		List<long> list = new List<long>();
		checked
		{
			int hour = unchecked(beginUtcDateTime.TimeOfDay.Hours / 2) * 2;
			long num = new DateTime(beginUtcDateTime.Year, beginUtcDateTime.Month, beginUtcDateTime.Day, hour, 0, 0).Ticks;
			int hour2 = unchecked(endUtcDateTime.TimeOfDay.Hours / 2) * 2;
			long ticks = new DateTime(endUtcDateTime.Year, endUtcDateTime.Month, endUtcDateTime.Day, hour2, 0, 0).Ticks;
			do
			{
				list.Add(num);
				num += Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.NumTicksPerBucket;
			}
			while (num <= ticks);
			return list;
		}
	}

	private bool EnsureCacheRegion(string entityIdentifier, bool neglectThrottledException = false)
	{
		try
		{
			return DataCacheWrapper.CreateRegion(entityIdentifier);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1382464u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.EnsureCacheRegion. Unexpected exception while trying to create a cache region individual entity: {0}", ex);
			if (neglectThrottledException && ex is SPDistributedCacheServerThrottledException)
			{
				return false;
			}
			throw;
		}
	}

	private List<Microsoft.Office.Server.FeedCache.FeedCacheEntry> EnsureAndRepopulateEntityRegion(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, bool isRemote, out Microsoft.Office.Server.FeedCache.LMTEntry lmtEntry, RepopulationType repopulationType = RepopulationType.Normal, bool neglectThrottledException = false)
	{
		using (new SPMonitoredScope("FeedCacheImplementation.EnsureAndRepopulateEntityRegion"))
		{
			lmtEntry = null;
			List<Microsoft.Office.Server.FeedCache.FeedCacheEntry> result = null;
			ULS.SendTraceTag(2126405u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.EnsureAndRepopulateEntityRegion() called with isRemote: {0}; repopulationType: {1}; neglectThrottledException: {2}", isRemote, repopulationType, neglectThrottledException);
			if (EnsureCacheRegion(entity.CacheRegionName, neglectThrottledException))
			{
				if (!isRemote && repopulationType != RepopulationType.Never)
				{
					result = RepopulateEntity(entity, out lmtEntry);
				}
				else
				{
					ULS.SendTraceTag(2126406u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.EnsureAndRepopulateEntityRegion() not repopulating as this is remote entity");
				}
			}
			else if (isRemote)
			{
				ULS.SendTraceTag(2159192u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.EnsureAndRepopulateEntityRegion() A remote entity region already exist, but we're missing data. We need to query the remote farm");
			}
			else if (repopulationType == RepopulationType.Force)
			{
				ULS.SendTraceTag(2126407u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.EnsureAndRepopulateEntityRegion() Forcefully repopulating as we were missing entries");
				result = RepopulateEntity(entity, out lmtEntry);
			}
			else
			{
				ULS.SendTraceTag(2126408u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.EnsureAndRepopulateEntityRegion() Not repopulating as region exist and forceRepop != true");
			}
			return result;
		}
	}

	private bool EnsureAndRepopulateLMTRegion(bool neglectThrottledException = false)
	{
		using (new SPMonitoredScope("FeedCacheImplementation.EnsureAndRepopulateLMTRegion"))
		{
			try
			{
				if (LMTCacheWrapper.CreateRegion(LastModifiedTimeRegionName))
				{
					RepopulateLMTRegionInternal();
					return true;
				}
				return false;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1382465u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.EnsureAndRepopulateLMTRegion. Unexpected exception while trying to create LMT region and repopulating it: {0}", ex);
				if (neglectThrottledException && ex is SPDistributedCacheServerThrottledException)
				{
					return false;
				}
				throw;
			}
		}
	}

	private bool PutInEntityRegion(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntry entry, TimeSpan cacheTTL, bool isRemote = false, RepopulationType repopulationType = RepopulationType.Normal)
	{
		if (cacheTTL <= TimeSpan.Zero)
		{
			ULS.SendTraceTag(1074314u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.PutInEntityRegion Not trying to add as the modified time is beyond our caching window");
			return true;
		}
		entry.PrepareForCache(entity);
		try
		{
			List<string> tags = ComputeEntryTags(entry, entity);
			ULS.SendTraceTag(2365319u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "FeedCacheImplementation.PutInEntityRegion: New entry being writen: identifier: {0}, modified time: {1}, tags: {2}, ttl: {3}", entry.CacheIdentifier, entry.EntryModifiedUtcTime, GetAllTagsForULSLog(tags), cacheTTL);
			if (DataCacheWrapper.Put(entry.CacheIdentifier, entry, cacheTTL, tags, entity.CacheRegionName) == null)
			{
				return false;
			}
		}
		catch (Exception ex)
		{
			if (!(ex is SPDistributedCacheRegionNotFoundException))
			{
				ULS.SendTraceTag(1074316u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.PutInEntityRegion() - Unexpected exception while trying to add a post: {0}", ex);
				throw;
			}
			ULS.SendTraceTag(1074315u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.PutInEntityRegion() - Entity region missing. Recreating and repopulating ...");
			EnsureAndRepopulateEntityRegion(entity, isRemote, out var _, repopulationType);
			try
			{
				if (DataCacheWrapper.Put(entry.CacheIdentifier, entry, cacheTTL, ComputeEntryTags(entry, entity), entity.CacheRegionName) == null)
				{
					return false;
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1382466u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.PutInEntityRegion() - Unexpected exception while trying to add a post after just creating a region: {0}", ex2);
				throw;
			}
		}
		return true;
	}

	private bool PutLMTEntryAndUnLock(string entityIdentifier, Microsoft.Office.Server.FeedCache.LMTEntry lastModifiedTime, TimeSpan cacheTTL, SPDataCacheLockHandle lockHandle)
	{
		if (cacheTTL <= TimeSpan.Zero)
		{
			ULS.SendTraceTag(2381078u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.PutInLMTRegion failed as the modified time is beyond our caching window");
			return false;
		}
		try
		{
			LMTCacheWrapper.PutAndUnlock(entityIdentifier, lastModifiedTime.Serialze(), lockHandle, cacheTTL, LastModifiedTimeRegionName);
		}
		catch (Exception ex)
		{
			if (ex is SPDistributedCachedObjectNotLockedException || ex is SPDistributedCacheKeyNotFoundException)
			{
				ULS.SendTraceTag(2381079u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.PutInLMTRegion() - Lock expired, try a simple Put.");
				return PutInLMTRegion(entityIdentifier, lastModifiedTime, cacheTTL, null);
			}
			if (ex is SPDistributedCacheRegionNotFoundException)
			{
				ULS.SendTraceTag(2381080u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.PutInLMTRegion() - LMT region missing. Can't do anything.");
				return false;
			}
			ULS.SendTraceTag(2381081u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.PutInLMTRegion() - Unexpected exception while adding LMT entry: {0}", ex);
			throw;
		}
		return true;
	}

	private bool PutInLMTRegion(string entityIdentifier, Microsoft.Office.Server.FeedCache.LMTEntry lastModifiedTime, TimeSpan cacheTTL, SPDataCacheItemVersion version)
	{
		if (cacheTTL <= TimeSpan.Zero)
		{
			ULS.SendTraceTag(1074317u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.PutInLMTRegion failed as the modified time is beyond our caching window");
			return false;
		}
		try
		{
			if (version == null)
			{
				LMTCacheWrapper.Put(entityIdentifier, lastModifiedTime.Serialze(), cacheTTL, LastModifiedTimeRegionName);
			}
			else
			{
				LMTCacheWrapper.Put(entityIdentifier, lastModifiedTime.Serialze(), version, cacheTTL, LastModifiedTimeRegionName);
			}
		}
		catch (Exception ex)
		{
			if (ex is SPDistributedCacheRegionNotFoundException)
			{
				ULS.SendTraceTag(1074318u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.PutInLMTRegion() - LMT region missing. Let's try to create it");
				EnsureAndRepopulateLMTRegion();
				try
				{
					if (version == null)
					{
						LMTCacheWrapper.Put(entityIdentifier, lastModifiedTime.Serialze(), cacheTTL, LastModifiedTimeRegionName);
					}
					else
					{
						LMTCacheWrapper.Put(entityIdentifier, lastModifiedTime.Serialze(), version, cacheTTL, LastModifiedTimeRegionName);
					}
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1382467u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.PutInLMTRegion() - Unexpected exception while adding LMT entry after just creating the region: {0}", ex2);
					throw;
				}
				return true;
			}
			if (ex is SPDistributedCachedObjectAlreadyLockedException)
			{
				ULS.SendTraceTag(2381082u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.PutInLMTRegion() - LMT Entry locked, the locking thread will update the LMT when it is done.");
				return false;
			}
			ULS.SendTraceTag(1074319u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.PutInLMTRegion() - Unexpected exception while adding LMT entry: {0}", ex);
			throw;
		}
		return true;
	}

	private bool RepopulateLMTRegionInternal()
	{
		using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.RepopulateLMTRegionInternal", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Repopulation_Duration);
		ULS.PerfmonIncrement(PCID.LMTRepopulationCount_Total, 1L);
		sPMicroblogUsageMonitoredScope.TelemetryEntry.MissingLMTRegionFound = true;
		try
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(UPA);
			if (proxy.PartitionIDs != null && proxy.PartitionIDs.Count > 0)
			{
				SPSiteSubscriptionIdentifier siteSubscriptionId = ((proxy.PartitionIDs[0] != SPServiceApplicationUtilities.DefaultPartitionId) ? new SPSiteSubscriptionIdentifier(proxy.PartitionIDs[0]) : SPSiteSubscriptionIdentifier.Default);
				SPServiceContext context = SPServiceContext.GetContext(UPA.ServiceApplicationProxyGroup, siteSubscriptionId);
				Microsoft.Office.Server.FeedCache.FeedCacheManager feedCacheManager = new Microsoft.Office.Server.FeedCache.FeedCacheManager(context);
				feedCacheManager.RepopulateLMT();
				try
				{
					string mySitePortalUrl = proxy.GetMySitePortalUrl(SPUrlZone.Default, context);
					Microsoft.Office.Server.FeedCache.FeedCacheUtils.SendRepopulationRequest(mySitePortalUrl, this);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1115806u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.RepopulateLMTRegionInternal() - Unexpected exception while trying to send repopulation request: {0}", ex);
					return false;
				}
			}
			return true;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1074320u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.RepopulateLMTRegionInternal() - Unexpected exception while trying to kick off repopulation timer job: {0}", ex2);
			return false;
		}
	}

	private List<Microsoft.Office.Server.FeedCache.FeedCacheEntry> RepopulateEntity(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, out Microsoft.Office.Server.FeedCache.LMTEntry lmtEntry)
	{
		ULS.SendTraceTag(1074321u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.RepopulateEntity() called for entity: {0}; ParentWebUrl: {1}", entity.CacheIdentifier, entity.ParentWebUrl);
		using (Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("FeedCacheImplementation.RepopulateEntity", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.FeedCacheImpl_Repopulation_Duration))
		{
			try
			{
				Microsoft.Office.Server.FeedCache.GetRecentEntries getRecentEntries = null;
				Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection feedCacheEntryCollection = null;
				DateTime? lastDeleted = null;
				lmtEntry = null;
				SPServiceContext sPServiceContext = SPServiceContext.Current;
				if (sPServiceContext == null)
				{
					SPSiteSubscriptionIdentifier siteSubscriptionId = new SPSiteSubscriptionIdentifier(entity.PartitionID);
					sPServiceContext = SPServiceContext.GetContext(UPA.ServiceApplicationProxyGroup, siteSubscriptionId);
				}
				getRecentEntries = Microsoft.Office.Server.FeedCache.FeedCacheRepopulation.GetEntityRepopulationCallback(entity.EntityType);
				if (getRecentEntries == null)
				{
					return null;
				}
				ULS.PerfmonIncrement(PCID.EntityRepopulationCount_Total, 1L);
				sPMicroblogUsageMonitoredScope.TelemetryEntry.EntityRepopHappened = true;
				try
				{
					feedCacheEntryCollection = getRecentEntries(sPServiceContext, entity, FeedCacheTTL, out lastDeleted);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1074323u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "FeedCacheImplementation.RepopulateEntity() - getRecentEntriesCallback threw an exception. Exception: {0}", ex.ToString());
					ULSEvent.eventSpsFeedCacheEntityRepopulationFailed.Send(entity.ParentWebUrl, ex.Message);
					sPMicroblogUsageMonitoredScope.TelemetryEntry.EntityRepopFailed = true;
				}
				if (feedCacheEntryCollection != null)
				{
					bool flag = true;
					List<Microsoft.Office.Server.FeedCache.FeedCacheEntry> entriesOfThisEntity = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntry>();
					if (feedCacheEntryCollection.Count > 0)
					{
						flag = AddFeedEntriesForRepop(entity, feedCacheEntryCollection, lastDeleted, out lmtEntry, out entriesOfThisEntity);
					}
					if (flag)
					{
						ULS.SendTraceTag(1074324u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCacheImplementation.RepopulateEntity() successfully finished");
						UpdateRepMarker(entity, failed: false);
						return entriesOfThisEntity;
					}
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(2434970u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "FeedCacheImplementation.RepopulateEntity() - Unknown exception: {0}", ex2.ToString());
				ULSEvent.eventSpsFeedCacheEntityRepopulationFailed.Send(entity.ParentWebUrl, ex2.Message);
				sPMicroblogUsageMonitoredScope.TelemetryEntry.EntityRepopFailed = true;
			}
		}
		ULS.SendTraceTag(1074325u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheImplementation.RepopulateEntity() failed");
		UpdateRepMarker(entity, failed: true);
		lmtEntry = null;
		return null;
	}

	private void UpdateRepMarker(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, bool failed)
	{
		if (!Microsoft.Office.Server.FeedCache.FeedCacheRepopulation.DoesEntityRepopulationCallbackExist(entity.EntityType))
		{
			return;
		}
		try
		{
			Microsoft.Office.Server.FeedCache.FeedCacheEntry feedCacheEntry = new Microsoft.Office.Server.FeedCache.FeedCacheEntry("Rep", entity);
			feedCacheEntry.EntryModifiedUtcTime = DateTime.UtcNow.Add(failed ? Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.RepFailMarkerValidity : Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.ConfigTTLTimeSpan);
			IEnumerable<string> tags = new string[1] { GetTagMarkerForEntity("Rep", entity) };
			DataCacheWrapper.Put(feedCacheEntry.CacheIdentifier, feedCacheEntry, Microsoft.Office.Server.FeedCache.FeedCacheManager.Constants.ConfigTTLTimeSpan, tags, entity.CacheRegionName);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1671452u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "FeedCacheImplementation.RepopulateEntity() - Unable to add Rep Marker to cache. Exception: {0}", ex);
		}
	}

	private Microsoft.Office.Server.FeedCache.FeedRangeCollection GetFeedRanges(Microsoft.Office.Server.FeedCache.FeedCacheEntity requestingEntity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities, DateTime? newerThanRequested, DateTime? olderThanRequested)
	{
		Microsoft.Office.Server.FeedCache.FeedRangeCollection feedRangeCollection = new Microsoft.Office.Server.FeedCache.FeedRangeCollection();
		Dictionary<string, object> lastModifiedTimes = GetLastModifiedTimes(followedEntities, out var resultsIncomplete, requestingEntity);
		List<string> missingLMTEntries = null;
		List<Microsoft.Office.Server.FeedCache.LMTEntry> lMTEntryList = Microsoft.Office.Server.FeedCache.FeedCacheUtils.GetLMTEntryList(lastModifiedTimes, out missingLMTEntries);
		lMTEntryList.Sort(new Microsoft.Office.Server.FeedCache.LMTEntry.SortDescending());
		DateTime minValue = DateTime.MinValue;
		Microsoft.Office.Server.FeedCache.LMTEntry lMTEntry = ((lMTEntryList.Count > 0) ? lMTEntryList[0] : null);
		DateTime dateTime;
		DateTime dateTime2;
		if (lMTEntry != null && lMTEntry.LastModifiedUtcTime > DateTime.MinValue)
		{
			minValue = lMTEntry.LastModifiedUtcTime;
			dateTime = minValue.AddHours(-128.0);
			if (olderThanRequested.HasValue)
			{
				dateTime2 = olderThanRequested.Value;
			}
			else
			{
				if (newerThanRequested.HasValue)
				{
					DateTime value = minValue;
					DateTime? dateTime3 = newerThanRequested;
					if (!(value > dateTime3))
					{
						dateTime2 = newerThanRequested.Value.AddHours(1.0);
						goto IL_00de;
					}
				}
				dateTime2 = minValue;
			}
			goto IL_00de;
		}
		return feedRangeCollection;
		IL_0140:
		DateTime dateTime4;
		if (dateTime4 < dateTime)
		{
			feedRangeCollection.BackwardVisibilityLimit = dateTime;
		}
		if (dateTime2 < dateTime || dateTime4 > minValue)
		{
			return feedRangeCollection;
		}
		if (dateTime2 < minValue)
		{
			minValue = dateTime2;
		}
		if (dateTime4 > dateTime)
		{
			dateTime = dateTime4;
		}
		DateTime earliestEntryUtcTime = DateTime.UtcNow.Subtract(FeedCacheTTL);
		DateTime value2 = DateTime.UtcNow.Subtract(RemoteFarmRepopulationInterval);
		Microsoft.Office.Server.FeedCache.MissingRemoteEntities missingRemoteEntities = new Microsoft.Office.Server.FeedCache.MissingRemoteEntities(UPA, requestingEntity, 20, earliestEntryUtcTime);
		foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntity followedEntity in followedEntities)
		{
			Microsoft.Office.Server.FeedCache.LMTEntry lMTEntry2 = null;
			object value3 = null;
			if (lastModifiedTimes.TryGetValue(followedEntity.CacheIdentifier, out value3))
			{
				lMTEntry2 = Microsoft.Office.Server.FeedCache.LMTEntry.TryDeserialize(value3);
			}
			if (lMTEntry2 == null)
			{
				ULS.PerfmonIncrement(PCID.LMTCacheMiss_Ratio, 1L);
				missingRemoteEntities.Add(followedEntity);
				continue;
			}
			if (lMTEntry2.RemoteQueryUtcTime.HasValue)
			{
				followedEntity.SetIsRemote();
				if (lMTEntry2.RemoteQueryUtcTime < value2)
				{
					missingRemoteEntities.Add(followedEntity, lMTEntry2.RemoteQueryUtcTime.Value);
				}
				continue;
			}
			List<long> list;
			if (lMTEntry2.ActivityBitmask == 0 && lMTEntry2.LastModifiedUtcTime != DateTime.MinValue)
			{
				DateTime endUtcDateTime = ((lMTEntry2.LastModifiedUtcTime < minValue) ? lMTEntry2.LastModifiedUtcTime : minValue);
				list = GetTicksBetweenDateTime(dateTime, endUtcDateTime);
			}
			else
			{
				list = GetActiveTicks(lMTEntry2, dateTime, minValue, int.MaxValue);
			}
			if (list.Count > 0)
			{
				feedRangeCollection.NewFeedRange(followedEntity, list, lMTEntry2);
			}
		}
		if (missingRemoteEntities.Count > 0)
		{
			Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection consolidatedEntries = new Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection();
			GetRemoteFeeds(consolidatedEntries, missingRemoteEntities, TimeSpan.MaxValue);
			List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> entityList = null;
			Microsoft.Office.Server.FeedCache.FeedCacheUtils.GetEntityAndTimeDictionary(missingRemoteEntities.MissingEntities, out entityList);
			lastModifiedTimes = GetLastModifiedTimes(entityList, out resultsIncomplete, requestingEntity);
			lMTEntryList = Microsoft.Office.Server.FeedCache.FeedCacheUtils.GetLMTEntryList(lastModifiedTimes, out missingLMTEntries);
			lMTEntryList.Sort(new Microsoft.Office.Server.FeedCache.LMTEntry.SortDescending());
			foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntity item in entityList)
			{
				Microsoft.Office.Server.FeedCache.LMTEntry lMTEntry3 = null;
				object value4 = null;
				if (lastModifiedTimes.TryGetValue(item.CacheIdentifier, out value4))
				{
					lMTEntry3 = Microsoft.Office.Server.FeedCache.LMTEntry.TryDeserialize(value4);
				}
				if (lMTEntry3 != null)
				{
					List<long> activeTicks = GetActiveTicks(lMTEntry3, dateTime, minValue, int.MaxValue);
					if (activeTicks.Count > 0)
					{
						feedRangeCollection.NewFeedRange(item, activeTicks, lMTEntry3);
					}
				}
			}
		}
		feedRangeCollection.Optimize(dateTime2, dateTime);
		return feedRangeCollection;
		IL_00de:
		if (newerThanRequested.HasValue)
		{
			dateTime4 = newerThanRequested.Value;
		}
		else
		{
			if (olderThanRequested.HasValue)
			{
				DateTime value5 = dateTime;
				DateTime? dateTime5 = olderThanRequested;
				if (!(value5 < dateTime5))
				{
					dateTime4 = olderThanRequested.Value.AddHours(-1.0);
					goto IL_0140;
				}
			}
			dateTime4 = dateTime;
		}
		goto IL_0140;
	}

	private static string GetAllTagsForULSLog(List<string> tags)
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (string tag in tags)
		{
			stringBuilder.Append(tag + "; ");
		}
		return stringBuilder.ToString();
	}

	private static void AddToLocalUrls(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entity.HasNoHomeGeo || string.IsNullOrEmpty(entity.UrlAuthority) || LocalURLs.Contains(entity.UrlAuthority) || LocalURLs.Contains(entity.UrlAuthority))
		{
			return;
		}
		lock (s_syncObject)
		{
			if (!LocalURLs.Contains(entity.UrlAuthority))
			{
				LocalURLs.Add(entity.UrlAuthority);
			}
		}
	}

	internal static bool IsLocal(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entity.HasNoHomeGeo)
		{
			return false;
		}
		if (!string.IsNullOrEmpty(entity.UrlAuthority))
		{
			return LocalURLs.Contains(entity.UrlAuthority);
		}
		return false;
	}
}
