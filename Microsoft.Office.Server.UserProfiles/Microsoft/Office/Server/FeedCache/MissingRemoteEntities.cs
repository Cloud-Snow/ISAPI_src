using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.FeedCache;

internal class MissingRemoteEntities
{
	internal Microsoft.Office.Server.FeedCache.FeedCacheEntity RequestingEntity { get; set; }

	internal List<string> MissingEntityURLs { get; set; }

	internal List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair> MissingEntities { get; set; }

	internal int MaxItemsPerEntity { get; set; }

	internal DateTime EarliestEntryUtcTime { get; set; }

	internal bool CanMakeCrossGeoCall { get; set; }

	internal int Count => MissingEntities.Count;

	internal MissingRemoteEntities(Microsoft.Office.Server.Administration.UserProfileApplication currentUpa, Microsoft.Office.Server.FeedCache.FeedCacheEntity requestingEntity, int maxItemsPerEntity, DateTime earliestEntryUtcTime)
	{
		RequestingEntity = requestingEntity;
		MaxItemsPerEntity = maxItemsPerEntity;
		EarliestEntryUtcTime = earliestEntryUtcTime;
		MissingEntityURLs = new List<string>();
		MissingEntities = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair>();
		CanMakeCrossGeoCall = DoesCrossGeoProxyExist(currentUpa);
	}

	internal static bool DoesCrossGeoProxyExist(Microsoft.Office.Server.Administration.UserProfileApplication currentUpa)
	{
		try
		{
			Microsoft.Office.Server.Administration.UserProfileServiceProxy serviceProxy = Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy;
			if (serviceProxy == null)
			{
				ULS.SendTraceTag(2187729u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "GetRemoteFeeds: serviceProxy is NULL. We can't proceed with the remote call");
				return false;
			}
			foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxy applicationProxy in serviceProxy.ApplicationProxies)
			{
				if (!(applicationProxy == null) && !(applicationProxy.AppID == currentUpa.Id) && Microsoft.Office.Server.FeedCache.FeedCacheUtils.IsSupportedRemoteFarm(applicationProxy) && applicationProxy.GetConnectedUpaMode() == Microsoft.Office.Server.Administration.UserProfileApplicationProxy.UPAConnectionMode.CrossGeo)
				{
					return true;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2365320u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "GetRemoteFeeds: Unexpected UPA or service proxy exception: {0}", ex);
			return false;
		}
		return false;
	}

	internal bool Add(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		return Add(entity, EarliestEntryUtcTime);
	}

	internal bool Add(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, DateTime earliestEntryUtcTime)
	{
		if (!CanMakeCrossGeoCall)
		{
			return false;
		}
		if (entity.PartitionID != RequestingEntity.PartitionID)
		{
			ULS.SendTraceTag(2214049u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "MissingRemoteEntities.Add: Unexpected X-Tenant entity");
			throw new InvalidOperationException();
		}
		if (!Microsoft.Office.Server.FeedCache.FeedCacheImplementation.IsLocal(entity))
		{
			MissingEntities.Add(new Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair(entity, earliestEntryUtcTime));
			if (!string.IsNullOrEmpty(entity.UrlAuthority) && !MissingEntityURLs.Contains(entity.UrlAuthority))
			{
				MissingEntityURLs.Add(entity.UrlAuthority);
			}
			return true;
		}
		return false;
	}
}
