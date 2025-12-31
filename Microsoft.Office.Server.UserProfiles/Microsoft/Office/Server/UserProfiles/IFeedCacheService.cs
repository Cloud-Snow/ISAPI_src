using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.ServiceModel;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[ServiceContract]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal interface IFeedCacheService
{
	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.FeedCacheFault))]
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/AddFeedEntry")]
	bool AddFeedEntry(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntry entry);

	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.FeedCacheFault))]
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/AddFeedEntries")]
	bool AddFeedEntries(Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection entries);

	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.FeedCacheFault))]
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/RemoveFeedEntry")]
	bool RemoveFeedEntry(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntry entry);

	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.FeedCacheFault))]
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/RemoveEntityFeed")]
	bool RemoveEntityFeed(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity);

	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.FeedCacheFault))]
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/RemoveInternalRegions")]
	bool RemoveInternalRegions(string webAppUrl);

	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.FeedCacheFault))]
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/GetConsolidatedFeed")]
	Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults GetConsolidatedFeed(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcRetEntity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions);

	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.FeedCacheFault))]
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/GetPublishedFeed")]
	Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults GetPublishedFeed(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcTargetEntity, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcViewingEntity, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions);

	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.FeedCacheFault))]
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/GetCategoricalFeed")]
	Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults GetCategoricalFeed(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcRetEntity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions);

	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.FeedCacheFault))]
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/GetThreadEntries")]
	Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection GetEntries(List<Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection> entryIdentifiers);

	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.FeedCacheFault))]
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/NewEntityFollower")]
	bool NewEntityFollower(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity);

	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.FeedCacheFault))]
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/IsEntityActivelyFollowed")]
	bool IsEntityActivelyFollowed(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity);

	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.FeedCacheFault))]
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/RefreshFollowedEntities")]
	bool RefreshFollowedEntities(List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities);

	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.FeedCacheFault))]
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/BulkLMTUpdate")]
	bool BulkLMTUpdate(Guid callerID, List<KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry>> lastModifiedTimes);

	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.FeedCacheFault))]
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/AddFeedEntriesForRepop")]
	bool AddFeedEntriesForRepop(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection entries, DateTime? lastDeleted);

	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.FeedCacheFault))]
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/IsRepopulationNeeded")]
	bool IsRepopulationNeeded(Guid callerID);

	[FaultContract(typeof(Microsoft.Office.Server.UserProfiles.FeedCacheFault))]
	[OperationContract(Action = "http://Microsoft.Office.Server.UserProfiles/GetFeeds")]
	Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection GetFeeds(Guid callerID, Microsoft.Office.Server.FeedCache.FeedCacheEntity requestingEntity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntityDateTimePair> entityNewerThanPair, int maxItemsPerEntity);
}
