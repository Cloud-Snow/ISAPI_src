using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.ServiceModel;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class FeedCacheServiceClient : Microsoft.Office.Server.UserProfiles.MossClientBase<Microsoft.Office.Server.UserProfiles.IFeedCacheService>, IDisposable
{
	protected override bool RequireDelegation => false;

	public FeedCacheServiceClient(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, SPServiceLoadBalancer loadBalancer)
		: base(proxy, loadBalancer)
	{
	}

	protected override void ExecuteOnChannel(string operationName, CodeBlock codeBlock)
	{
		try
		{
			ULS.SendTraceTag(791499u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "Calling FeedCacheService.{0}", operationName);
			base.ExecuteOnChannel(operationName, codeBlock);
			ULS.SendTraceTag(2126426u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "Call FeedCacheService.{0} ended successfully", operationName);
		}
		catch (FaultException<Microsoft.Office.Server.UserProfiles.FeedCacheFault> ex)
		{
			ULS.SendTraceTag(791500u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "Exception occured in ExecuteOnChannel: {0}", ex);
			throw new UserProfileException(ex.Detail.FailureDetail, ex);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2126427u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "Exception occured in ExecuteOnChannel: {0}", ex2);
			throw new UserProfileException(ex2.Message, ex2);
		}
	}

	protected override string VirtualPath()
	{
		return "FeedCacheService.svc";
	}

	internal bool AddFeedEntry(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntry entry)
	{
		bool retVal = false;
		ExecuteOnChannel("AddFeedEntry", delegate(Microsoft.Office.Server.UserProfiles.IFeedCacheService channel)
		{
			retVal = channel.AddFeedEntry(entity, entry);
		});
		return retVal;
	}

	internal bool AddFeedEntries(Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection entries)
	{
		bool retVal = false;
		ExecuteOnChannel("AddFeedEntries", delegate(Microsoft.Office.Server.UserProfiles.IFeedCacheService channel)
		{
			retVal = channel.AddFeedEntries(entries);
		});
		return retVal;
	}

	internal bool RemoveFeedEntry(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntry entry)
	{
		bool retVal = false;
		ExecuteOnChannel("RemoveFeedEntry", delegate(Microsoft.Office.Server.UserProfiles.IFeedCacheService channel)
		{
			retVal = channel.RemoveFeedEntry(entity, entry);
		});
		return retVal;
	}

	internal bool RemoveEntityFeed(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		bool retVal = false;
		ExecuteOnChannel("RemoveEntityFeed", delegate(Microsoft.Office.Server.UserProfiles.IFeedCacheService channel)
		{
			retVal = channel.RemoveEntityFeed(entity);
		});
		return retVal;
	}

	internal bool RemoveInternalRegions()
	{
		bool retVal = false;
		ExecuteOnChannel("RemoveInternalRegions", delegate(Microsoft.Office.Server.UserProfiles.IFeedCacheService channel)
		{
			retVal = channel.RemoveInternalRegions(null);
		});
		return retVal;
	}

	internal Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults GetPublishedFeed(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcTargetEntity, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcViewingEntity, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions)
	{
		Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults retVal = null;
		ExecuteOnChannel("GetPublishedFeed", delegate(Microsoft.Office.Server.UserProfiles.IFeedCacheService channel)
		{
			retVal = channel.GetPublishedFeed(fcTargetEntity, fcViewingEntity, fcRetOptions);
		});
		return retVal;
	}

	internal Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults GetConsolidatedFeed(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcRetEntity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions)
	{
		Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults retVal = null;
		ExecuteOnChannel("GetConsolidatedFeed", delegate(Microsoft.Office.Server.UserProfiles.IFeedCacheService channel)
		{
			retVal = channel.GetConsolidatedFeed(fcRetEntity, followedEntities, fcRetOptions);
		});
		return retVal;
	}

	internal Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults GetCategoricalFeed(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcRetEntity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions)
	{
		Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults retVal = null;
		ExecuteOnChannel("GetCategoricalFeed", delegate(Microsoft.Office.Server.UserProfiles.IFeedCacheService channel)
		{
			retVal = channel.GetCategoricalFeed(fcRetEntity, followedEntities, fcRetOptions);
		});
		return retVal;
	}

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection GetEntries(List<Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection> entryIdentifiers)
	{
		Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection retVal = null;
		ExecuteOnChannel("GetEntries", delegate(Microsoft.Office.Server.UserProfiles.IFeedCacheService channel)
		{
			retVal = channel.GetEntries(entryIdentifiers);
		});
		return retVal;
	}

	internal bool NewEntityFollower(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		bool retVal = false;
		ExecuteOnChannel("NewEntityFollower", delegate(Microsoft.Office.Server.UserProfiles.IFeedCacheService channel)
		{
			retVal = channel.NewEntityFollower(entity);
		});
		return retVal;
	}

	internal bool IsEntityActivelyFollowed(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
	{
		bool retVal = false;
		ExecuteOnChannel("IsEntityActivelyFollowed", delegate(Microsoft.Office.Server.UserProfiles.IFeedCacheService channel)
		{
			retVal = channel.IsEntityActivelyFollowed(entity);
		});
		return retVal;
	}

	internal bool RefreshFollowedEntities(List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities)
	{
		bool retVal = false;
		ExecuteOnChannel("RefreshFollowedEntities", delegate(Microsoft.Office.Server.UserProfiles.IFeedCacheService channel)
		{
			retVal = channel.RefreshFollowedEntities(followedEntities);
		});
		return retVal;
	}

	internal bool BulkLMTUpdate(Guid callerID, List<KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry>> lastModifiedTimes)
	{
		bool retVal = false;
		ExecuteOnChannel("BulkLMTUpdate", delegate(Microsoft.Office.Server.UserProfiles.IFeedCacheService channel)
		{
			retVal = channel.BulkLMTUpdate(callerID, lastModifiedTimes);
		});
		return retVal;
	}

	internal bool AddFeedEntriesForRepop(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection entries, DateTime? lastDeleted)
	{
		bool retVal = false;
		ExecuteOnChannel("AddFeedEntriesForRepop", delegate(Microsoft.Office.Server.UserProfiles.IFeedCacheService channel)
		{
			retVal = channel.AddFeedEntriesForRepop(entity, entries, lastDeleted);
		});
		return retVal;
	}

	internal bool IsRepopulationNeeded(Guid callerID)
	{
		bool retVal = false;
		ExecuteOnChannel("IsRepopulationNeeded", delegate(Microsoft.Office.Server.UserProfiles.IFeedCacheService channel)
		{
			retVal = channel.IsRepopulationNeeded(callerID);
		});
		return retVal;
	}

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection GetFeeds(Guid callerID, Microsoft.Office.Server.FeedCache.FeedCacheEntity requestingEntity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair> entityNewerThanPair, int maxItemsPerEntity)
	{
		Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection retVal = null;
		ExecuteOnChannel("GetFeeds", delegate(Microsoft.Office.Server.UserProfiles.IFeedCacheService channel)
		{
			retVal = channel.GetFeeds(callerID, requestingEntity, entityNewerThanPair, maxItemsPerEntity);
		});
		return retVal;
	}
}
