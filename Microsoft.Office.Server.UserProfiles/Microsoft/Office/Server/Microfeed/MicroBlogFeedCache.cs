using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.FeedCache;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

internal class MicroBlogFeedCache
{
	private Microsoft.Office.Server.FeedCache.FeedCacheManager m_FeedCache;

	private MicroBlogEntity m_MBTarget;

	private MicroBlogEntity m_MBViewer;

	private Microsoft.Office.Server.FeedCache.FeedCacheEntity FeedCacheTargetEntity
	{
		get
		{
			if (!MicroBlogEntity.IsNullOrPlaceholder(m_MBTarget))
			{
				return m_MBTarget.FeedCacheEntity();
			}
			ULS.SendTraceTag(1975306u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogFeedCache Target Entity missing or invalid.");
			throw new MicrofeedException(SPMicrofeedStatusCode.InvalidEntityIdentifier);
		}
	}

	internal MicroBlogFeedCache(MicroBlogEntity mbEntity, MicroBlogEntity mbViewer = null, SPServiceContext context = null)
	{
		m_MBTarget = mbEntity;
		m_MBViewer = mbViewer;
		if (!MicroBlogEntity.IsNullOrPlaceholder(m_MBTarget) && (m_MBTarget.SiteID != Guid.Empty || SPServiceContext.Current != null) && MicroBlogEntity.HasPersistedPubfeed(m_MBTarget))
		{
			m_FeedCache = MBUtilities.GetFeedCacheForObject(FeedCacheTargetEntity);
			return;
		}
		context = context ?? ((Microsoft.Office.Server.Microfeed.SPMicrofeedContext.Current != null) ? Microsoft.Office.Server.Microfeed.SPMicrofeedContext.Current.ServiceContext : null);
		if (context != null)
		{
			m_FeedCache = new Microsoft.Office.Server.FeedCache.FeedCacheManager(context);
			return;
		}
		ULS.SendTraceTag(1975307u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogFeedCache Entity or Context for FeedCache is missing or invalid.");
		throw new MicrofeedException(SPMicrofeedStatusCode.InvalidEntityIdentifier);
	}

	internal SPMicrofeedPost GetMicrofeedPost(SPMicrofeedRetrievalOptions retOptions, string mbPostUniqueID)
	{
		using (new SPMonitoredScope("MicroBlogFeedCache.GetMicrofeedPost"))
		{
			Microsoft.Office.Server.FeedCache.FeedCacheEntity feedCacheTargetEntity = FeedCacheTargetEntity;
			List<Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection> list = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection>();
			Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection feedCacheEntryIdentifierCollection = new Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection(feedCacheTargetEntity);
			feedCacheEntryIdentifierCollection.EntryIdentifiers.Add(Guid.Parse(mbPostUniqueID).ToString("N"));
			list.Add(feedCacheEntryIdentifierCollection);
			Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection publishedThreads = GetPublishedThreads(list);
			using IEnumerator<Microsoft.Office.Server.FeedCache.FeedCacheEntry> enumerator = publishedThreads.GetEnumerator();
			if (enumerator.MoveNext())
			{
				Microsoft.Office.Server.FeedCache.FeedCacheEntry current = enumerator.Current;
				return GetMicroBlogPost(retOptions, current);
			}
		}
		throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorFetchingConsolidatedFeed);
	}

	internal static SPMicrofeedPost GetMicroBlogPost(MicroBlogEntity mbCurrentUser, Microsoft.Office.Server.FeedCache.FeedCacheEntry mbCacheEntry)
	{
		SPMicrofeedPost sPMicrofeedPost = null;
		try
		{
			SPMicrofeedRetrievalOptions sPMicrofeedRetrievalOptions = new SPMicrofeedRetrievalOptions();
			sPMicrofeedRetrievalOptions.CurrentUser = mbCurrentUser;
			sPMicrofeedRetrievalOptions.IncludedTypes = MicroBlogType.MyAllPosts;
			sPMicrofeedRetrievalOptions.FeedSource = Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.ConsolidatedFeed;
			return new SPMicrofeedPost(sPMicrofeedRetrievalOptions, mbCacheEntry);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1434333u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogFeedCache.GetMicroBlogPost Exception:[{0}]", ex.ToString());
			return null;
		}
	}

	internal static SPMicrofeedPost GetMicroBlogPost(SPMicrofeedRetrievalOptions retOptions, Microsoft.Office.Server.FeedCache.FeedCacheEntry mbCacheEntry)
	{
		SPMicrofeedPost result = null;
		try
		{
			if (mbCacheEntry.MicroBlogType != 0)
			{
				result = new SPMicrofeedPost(retOptions, mbCacheEntry);
			}
			else
			{
				ULS.SendTraceTag(1646933u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroblogFeedCache.GetMicroBlogPost Entity:[{0}] Entry[{1}] suppressed by cache", mbCacheEntry.CacheRegionEntity, mbCacheEntry.EntryIdentifier);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1091655u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroblogFeedCache.GetMicroBlogPost Exception:[{0}]", ex.ToString());
			throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorFetchingPublishedFeed, ex);
		}
		return result;
	}

	internal SPMicrofeedStatusCode PublishPost(SPMicrofeedPost mbPost)
	{
		ULS.SendTraceTag(6588579u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Begin PublishPost()");
		using (new SPMonitoredScope("MicroBlogFeedCache.PublishPost"))
		{
			try
			{
				Microsoft.Office.Server.FeedCache.FeedCacheEntity feedCacheTargetEntity = FeedCacheTargetEntity;
				Microsoft.Office.Server.FeedCache.FeedCacheEntry feedCacheEntry = mbPost.FeedCacheEntry();
				if (mbPost.CurrentUser.AddCacheEntry(feedCacheTargetEntity, feedCacheEntry))
				{
					ULS.SendTraceTag(1975308u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroBlogFeedCache.PublishPost() queued to cache: entity {0} entry {1}", feedCacheTargetEntity.CacheIdentifier, feedCacheEntry.EntryIdentifier);
					ULS.SendTraceTag(6588608u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "End PublishPost() added to aggregation queue");
					return SPMicrofeedStatusCode.Success;
				}
				if (m_FeedCache.AddFeedEntry(feedCacheTargetEntity, feedCacheEntry))
				{
					ULS.SendTraceTag(1975309u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroBlogFeedCache.PublishPost() put in cache: entity {0} entry {1}", feedCacheTargetEntity.CacheIdentifier, feedCacheEntry.EntryIdentifier);
					ULS.SendTraceTag(6588609u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "End PublishPost() pushed to cache");
					return SPMicrofeedStatusCode.Success;
				}
				ULS.SendTraceTag(1590785u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogFeedCache.PublishPost() : FeedCache.AddFeedEntry failed : entity {0} entry {1}", feedCacheTargetEntity.CacheIdentifier, feedCacheEntry.EntryIdentifier);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(313305u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogFeedCache.PublishPost() : {0}", ex.ToString());
			}
		}
		ULS.SendTraceTag(6588610u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "End PublishPost() returning MicroBlogPost_Error_PublishingToCache");
		return SPMicrofeedStatusCode.MicroBlogPost_Error_PublishingToCache;
	}

	internal bool Commit(Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection entries)
	{
		using (new SPMonitoredScope("MicroBlogFeedCache.Commit"))
		{
			try
			{
				if (entries == null || entries.Count == 0)
				{
					return true;
				}
				ULS.SendTraceTag(1975310u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroBlogFeedCache.Commit : Committing {0} Posts to cache", entries.Count);
				if (m_FeedCache.AddFeedEntries(entries))
				{
					return true;
				}
				ULS.SendTraceTag(1975311u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogFeedCache.Commit : FeedCache.AddFeedEntries returned false");
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1975312u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogFeedCache.Commit : {0}", ex.ToString());
			}
		}
		return false;
	}

	internal SPMicrofeedStatusCode DeletePost(SPMicrofeedPost mbPost)
	{
		return DeletePost(mbPost.UniqueID.ToString("N"));
	}

	internal SPMicrofeedStatusCode DeletePost(string uniqueID)
	{
		SPMicrofeedStatusCode result = SPMicrofeedStatusCode.Success;
		using (new SPMonitoredScope("MicroBlogFeedCache.DeletePost"))
		{
			try
			{
				Microsoft.Office.Server.FeedCache.FeedCacheEntity feedCacheTargetEntity = FeedCacheTargetEntity;
				m_FeedCache.RemoveFeedEntry(feedCacheTargetEntity, new Microsoft.Office.Server.FeedCache.FeedCacheEntry(uniqueID));
			}
			catch (Exception ex)
			{
				result = SPMicrofeedStatusCode.MicroBlogPost_Error_DeletingFromCache;
				ULS.SendTraceTag(313306u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogFeedCache.DeletePost() : {0}", ex.ToString());
			}
		}
		return result;
	}

	internal Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults GetPublishedItems(SPMicrofeedRetrievalOptions retOptions)
	{
		using (new SPMonitoredScope("MicroBlogFeedCache.GetPublishedItems"))
		{
			Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults result = new Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults();
			if (retOptions.PubFeedType == SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType.Recent)
			{
				result = GetPublishedFeed(retOptions);
			}
			else if (retOptions.CurrentUser.EntityType != MicroBlogEntityType.User)
			{
				result = GetPublishedFeed(retOptions);
			}
			else
			{
				List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities = m_MBTarget.GetFollowedEntities(Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Document | Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Site);
				Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcRetEntity = new Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity(m_MBTarget);
				Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions = retOptions.FeedCacheRetrievalOptions();
				if (retOptions.FeedSource.HasFlag(Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.ConsolidatedFeed))
				{
					using (new SPMonitoredScope("MicroBlogFeedCache.GetConsolidatedFeed"))
					{
						result = m_FeedCache.GetConsolidatedFeed(fcRetEntity, followedEntities, fcRetOptions);
					}
				}
				else if (retOptions.FeedSource.HasFlag(Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.CategoricalFeed))
				{
					using (new SPMonitoredScope("MicroBlogFeedCache.GetCategoricalFeed"))
					{
						result = m_FeedCache.GetCategoricalFeed(fcRetEntity, followedEntities, fcRetOptions);
					}
				}
			}
			return result;
		}
	}

	private Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults GetPublishedFeed(SPMicrofeedRetrievalOptions retOptions)
	{
		using (new SPMonitoredScope("MicroBlogFeedCache.GetPublishedFeed"))
		{
			Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcTargetEntity = new Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity(m_MBTarget, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity.LookupColleagues.DoNotLookupColleagues);
			Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions = retOptions.FeedCacheRetrievalOptions();
			Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcViewingEntity = null;
			if (m_MBViewer != null && m_MBViewer != m_MBTarget)
			{
				fcViewingEntity = new Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity(m_MBViewer);
			}
			else if (SPMicrofeedManager.IsOsc(retOptions, SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType.Recent))
			{
				string authenticatedUserAccountName = Microsoft.Office.Server.Microfeed.SPMicrofeedContext.CurrentOrThrow.AuthenticatedUserAccountName;
				if (string.Compare(m_MBTarget.AccountName, authenticatedUserAccountName, StringComparison.OrdinalIgnoreCase) != 0)
				{
					m_MBViewer = new MicroBlogEntity(authenticatedUserAccountName, MicroBlogEntity.Placeholder.UserAccount, m_MBTarget.PartitionID);
					fcViewingEntity = new Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity(m_MBViewer, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity.LookupColleagues.DoNotLookupColleagues);
				}
			}
			return m_FeedCache.GetPublishedFeed(fcTargetEntity, fcViewingEntity, fcRetOptions);
		}
	}

	internal Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection GetPublishedThreads(List<Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection> entryIdentifiers)
	{
		using (new SPMonitoredScope("MicroBlogFeedCache.GetPublishedThreads"))
		{
			return m_FeedCache.GetEntries(entryIdentifiers);
		}
	}

	internal bool RepopulateLMT()
	{
		return m_FeedCache.RepopulateLMT();
	}

	internal bool ValidateSecureHash(DateTime timeStamp, string secureHash)
	{
		return m_FeedCache.ValidateSecureHash(timeStamp, secureHash);
	}
}
