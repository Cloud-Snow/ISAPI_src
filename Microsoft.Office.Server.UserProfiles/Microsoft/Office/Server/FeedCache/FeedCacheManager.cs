using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.FeedCache;

internal sealed class FeedCacheManager
{
	internal class Constants
	{
		internal const char Separator = '-';

		internal const int MaxExternalIdentifierLength = 150;

		internal const int MaxVelocityFeedQueries = 60;

		internal const int MaxBulkPublishedFeedQueries = 60;

		internal const int GetPublishedFeedTagsDelta = 10;

		internal const string GuidFormatString = "N";

		internal const string LastModifiedTimeRegionPrefix = "LMT";

		internal const string VelocityCachePrefix = "FeedCache";

		internal const string MinSupportedRemoteFarmVersionString = "15.0.20.0";

		internal const string DeletionMarker = "Del";

		internal const string RepMarker = "Rep";

		internal const string EmptyFeedMarker = "Empty";

		internal const string RepopulationStatus = "RepStatus";

		internal const string PredefinedRegionPrefix = "NonUser_";

		internal const int DefaultObjectCountLimit = 500;

		internal const int DefaultRoomForGrowth = 200;

		internal const int DefaultTTLHours = 168;

		internal const int LMTDeltaTTLHours = 168;

		internal const int RemoteFarmRepopulationMinutes = 60;

		internal const int EntityCleanupLockSeconds = 120;

		internal const int DefaultRemoteFarmQueryTimeoutMS = 20;

		internal const int GetFeedsTimeoutSecs = 10;

		internal const int NumTagsInADay = 12;

		internal const int NumHoursPerTag = 2;

		internal const int NumBitsInBitMask = 64;

		internal const int RepopulationRetryLimit = 3;

		internal const int LMTRepopulationBatchSize = 1000;

		internal const int MaxRemoteFarmEntriesPerEntity = 20;

		internal const int SPDistributedCacheBulkGetLimit = 6000;

		internal const int MaxCategoricalVelocityFeedQueries = 100;

		internal const int TargetCategoricalVelocityFeedQueries = 20;

		internal const int PredefinedRegionCount = 1000;

		internal const int DataCacheLogDuration = 1000;

		internal const int DataCacheLockTimeout = 100;

		internal const int DataCacheCreationRetryTimeout = 30000;

		internal static readonly TimeSpan ConfigTTLTimeSpan = TimeSpan.FromDays(200.0);

		internal static readonly TimeSpan RepFailMarkerValidity = TimeSpan.FromMinutes(15.0);

		internal static long NumTicksPerBucket = GetTicksPerBucket();

		internal static Version MinSupportedRemoteFarmVersion = GetMinSupportedRemoteFarmVersion();

		internal static string[] PredefinedRegionNames = GetPredefinedRegionNames();

		private static string[] GetPredefinedRegionNames()
		{
			string[] array = new string[1000];
			for (int i = 0; i < 1000; i = checked(i + 1))
			{
				array[i] = "NonUser_" + i.ToString(CultureInfo.InvariantCulture);
			}
			return array;
		}

		private static long GetTicksPerBucket()
		{
			return TimeSpan.FromHours(2.0).Ticks;
		}

		private static Version GetMinSupportedRemoteFarmVersion()
		{
			return new Version("15.0.20.0");
		}

		internal static bool CheckExternalIdentifierLength(string identifier)
		{
			if (!string.IsNullOrEmpty(identifier) && identifier.Length > 150)
			{
				return false;
			}
			return true;
		}
	}

	private SPServiceContext m_serviceContext;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UPAProxy;

	private Guid m_partitionID;

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy UPAProxy => m_UPAProxy;

	internal SPServiceContext ServiceContext => m_serviceContext;

	internal FeedCacheManager()
		: this(SPServiceContext.Current)
	{
	}

	internal FeedCacheManager(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		m_UPAProxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext);
		m_partitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		m_serviceContext = serviceContext;
	}

	internal FeedCacheManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy, Guid partitionID)
	{
		if (null == upaProxy)
		{
			throw new ArgumentNullException("upaProxy");
		}
		m_UPAProxy = upaProxy;
		m_partitionID = partitionID;
		SPSiteSubscriptionIdentifier siteSubscriptionId = new SPSiteSubscriptionIdentifier(partitionID);
		m_serviceContext = SPServiceContext.GetContext(upaProxy.ServiceApplicationProxyGroup, siteSubscriptionId);
	}

	internal bool AddFeedEntry(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntry entry)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entity.PartitionID != m_partitionID)
		{
			throw new InvalidOperationException();
		}
		using (new SPMonitoredScope("FeedCacheManager.AddFeedEntry"))
		{
			using Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient feedCacheServiceClient = UPAProxy.GetFeedCacheServiceClient();
			return feedCacheServiceClient.AddFeedEntry(entity, entry);
		}
	}

	internal bool AddFeedEntries(Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection entries)
	{
		if (entries == null || entries.Count == 0)
		{
			throw new ArgumentNullException("entries");
		}
		if (entries.PartitionID != m_partitionID)
		{
			throw new InvalidOperationException();
		}
		using (new SPMonitoredScope("FeedCacheManager.AddFeedEntries"))
		{
			using Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient feedCacheServiceClient = UPAProxy.GetFeedCacheServiceClient();
			return feedCacheServiceClient.AddFeedEntries(entries);
		}
	}

	internal bool RemoveFeedEntry(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntry entry)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entity.PartitionID != m_partitionID)
		{
			throw new InvalidOperationException();
		}
		using Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient feedCacheServiceClient = UPAProxy.GetFeedCacheServiceClient();
		return feedCacheServiceClient.RemoveFeedEntry(entity, entry);
	}

	internal bool RemoveEntityFeed(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (!entity.UseUniqueRegion)
		{
			throw new ArgumentException(string.Empty, "entity");
		}
		if (entity.PartitionID != m_partitionID)
		{
			throw new InvalidOperationException();
		}
		using Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient feedCacheServiceClient = UPAProxy.GetFeedCacheServiceClient();
		return feedCacheServiceClient.RemoveEntityFeed(entity);
	}

	internal Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults GetPublishedFeed(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcTargetEntity, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcViewingEntity, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions)
	{
		if (fcTargetEntity == null)
		{
			throw new ArgumentNullException("fcTargetEntity");
		}
		if (fcRetOptions == null)
		{
			throw new ArgumentNullException("fcRetOptions");
		}
		if (fcTargetEntity.PartitionID != m_partitionID)
		{
			throw new InvalidOperationException();
		}
		using (new SPMonitoredScope("FeedCacheManager.GetPublishedFeed", TraceSeverity.Medium, (ISPScopedPerformanceMonitor[])null))
		{
			using Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient feedCacheServiceClient = UPAProxy.GetFeedCacheServiceClient();
			return feedCacheServiceClient.GetPublishedFeed(fcTargetEntity, fcViewingEntity, fcRetOptions);
		}
	}

	internal Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults GetConsolidatedFeed(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcRetEntity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions)
	{
		if (fcRetEntity == null)
		{
			throw new ArgumentNullException("fcRetEntity");
		}
		if (fcRetOptions == null)
		{
			throw new ArgumentNullException("fcRetOptions");
		}
		if (followedEntities == null || followedEntities.Count == 0)
		{
			throw new ArgumentNullException("followedEntities");
		}
		if (fcRetEntity.PartitionID != m_partitionID)
		{
			throw new InvalidOperationException();
		}
		using (new SPMonitoredScope("FeedCacheManager.GetConsolidatedFeed", TraceSeverity.Medium, (ISPScopedPerformanceMonitor[])null))
		{
			using Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient feedCacheServiceClient = UPAProxy.GetFeedCacheServiceClient();
			return feedCacheServiceClient.GetConsolidatedFeed(fcRetEntity, followedEntities, fcRetOptions);
		}
	}

	internal Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults GetCategoricalFeed(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcRetEntity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions)
	{
		if (fcRetEntity == null)
		{
			throw new ArgumentNullException("fcRetEntity");
		}
		if (fcRetOptions == null)
		{
			throw new ArgumentNullException("fcRetOptions");
		}
		if (followedEntities == null || followedEntities.Count == 0)
		{
			throw new ArgumentNullException("followedEntities");
		}
		if (fcRetEntity.PartitionID != m_partitionID)
		{
			throw new InvalidOperationException();
		}
		using (new SPMonitoredScope("FeedCacheManager.GetCategoricalFeed", TraceSeverity.Medium, (ISPScopedPerformanceMonitor[])null))
		{
			using Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient feedCacheServiceClient = UPAProxy.GetFeedCacheServiceClient();
			return feedCacheServiceClient.GetCategoricalFeed(fcRetEntity, followedEntities, fcRetOptions);
		}
	}

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection GetEntries(List<Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection> entryIdentifiersCollection)
	{
		if (entryIdentifiersCollection == null || entryIdentifiersCollection.Count == 0)
		{
			throw new ArgumentNullException("entryIdentifiersCollection");
		}
		if (entryIdentifiersCollection[0].Entity.PartitionID != m_partitionID)
		{
			throw new InvalidOperationException();
		}
		using Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient feedCacheServiceClient = UPAProxy.GetFeedCacheServiceClient();
		return feedCacheServiceClient.GetEntries(entryIdentifiersCollection);
	}

	internal bool NewEntityFollower(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entity.PartitionID != m_partitionID)
		{
			throw new InvalidOperationException();
		}
		using Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient feedCacheServiceClient = UPAProxy.GetFeedCacheServiceClient();
		return feedCacheServiceClient.NewEntityFollower(entity);
	}

	internal bool IsEntityActivelyFollowed(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entity.PartitionID != m_partitionID)
		{
			throw new InvalidOperationException();
		}
		using Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient feedCacheServiceClient = UPAProxy.GetFeedCacheServiceClient();
		return feedCacheServiceClient.IsEntityActivelyFollowed(entity);
	}

	internal bool RefreshFollowedEntities(List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities)
	{
		if (followedEntities == null || followedEntities.Count == 0)
		{
			throw new ArgumentNullException("followedEntities");
		}
		if (followedEntities[0].PartitionID != m_partitionID)
		{
			throw new InvalidOperationException();
		}
		using Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient feedCacheServiceClient = UPAProxy.GetFeedCacheServiceClient();
		return feedCacheServiceClient.RefreshFollowedEntities(followedEntities);
	}

	internal bool RepopulateEntity(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entity.PartitionID != m_partitionID)
		{
			throw new InvalidOperationException();
		}
		Microsoft.Office.Server.FeedCache.GetRecentEntries value = null;
		Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection feedCacheEntryCollection = null;
		DateTime? lastDeleted = null;
		if (UPAProxy.GetConnectedUpaMode() == Microsoft.Office.Server.Administration.UserProfileApplicationProxy.UPAConnectionMode.CrossGeo)
		{
			ULS.SendTraceTag(2159193u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheManager.RepopulateEntity() - Unexpected repopulation request on a cross-geo UPAProxy.");
			return false;
		}
		if (!Microsoft.Office.Server.FeedCache.FeedCacheRepopulation.s_getRecentEntityDelegateMap.TryGetValue(entity.EntityType, out value))
		{
			return false;
		}
		try
		{
			if (value != null)
			{
				feedCacheEntryCollection = value(ServiceContext, entity, TimeSpan.FromHours(UPAProxy.FeedCacheTTLHours), out lastDeleted);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1671713u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "FeedCacheManager.RepopulateEntity() - getRecentEntriesCallback raised an exception. Exception: {0}", ex);
			return false;
		}
		if (feedCacheEntryCollection != null && feedCacheEntryCollection.Count > 0)
		{
			using (Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient feedCacheServiceClient = UPAProxy.GetFeedCacheServiceClient())
			{
				return feedCacheServiceClient.AddFeedEntriesForRepop(entity, feedCacheEntryCollection, lastDeleted);
			}
		}
		return true;
	}

	internal bool RepopulateLMT()
	{
		return RepopulateLMT(UPAProxy);
	}

	internal static bool RepopulateLMT(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy)
	{
		Microsoft.Office.Server.UserProfiles.LMTRepopulationJob lMTRepopulationJob = Microsoft.Office.Server.UserProfiles.LMTRepopulationJob.GetLMTRepopulationJob(upaProxy);
		if (lMTRepopulationJob != null)
		{
			lMTRepopulationJob.IsDisabled = false;
			lMTRepopulationJob.RepopulationNeeded = true;
			lMTRepopulationJob.RunNow();
			return true;
		}
		return false;
	}

	internal bool RemoveInternalRegions()
	{
		if (!UPAProxy.CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.All))
		{
			throw new UnauthorizedAccessException();
		}
		using Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient feedCacheServiceClient = UPAProxy.GetFeedCacheServiceClient();
		return feedCacheServiceClient.RemoveInternalRegions();
	}

	internal bool ValidateSecureHash(DateTime timeStamp, string secureHash)
	{
		return Microsoft.Office.Server.FeedCache.FeedCacheUtils.ValidateSecureHash(timeStamp, secureHash, UPAProxy.Secret);
	}
}
