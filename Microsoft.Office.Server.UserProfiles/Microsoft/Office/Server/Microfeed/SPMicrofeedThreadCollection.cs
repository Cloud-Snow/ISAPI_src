using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.ActivityFeed;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedThreadCollection", ServerTypeId = "B1046032-7E28-4B9E-A0C7-C1A3043E3EA0", CollectionChildItemType = typeof(SPMicrofeedThread), ValueObject = true)]
[Obsolete("Please use SPSocialThread[] instead", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMicrofeedThreadCollection : IEnumerable<SPMicrofeedThread>, IEnumerable
{
	private List<SPMicrofeedThread> mbThreads;

	private MicroBlogEntity m_mbThreadOwner;

	private MicroBlogEntity CurrentUser;

	private object m_Lock;

	private List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTypeCountPair> m_FollowedCounts = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTypeCountPair>();

	private bool m_CanCurrentUserAddToThreadOwner;

	[ClientCallableProperty(SetProperty = false)]
	public int CurrentUserUnreadMentionCount { get; internal set; }

	internal List<Microsoft.Office.Server.FeedCache.FeedCacheEntityTypeCountPair> FollowedCounts => m_FollowedCounts;

	internal bool CanCurrentUserAddToThreadOwner => m_CanCurrentUserAddToThreadOwner;

	[ClientCallableProperty(SetProperty = false)]
	internal DateTime OldestProcessed { get; private set; }

	[ClientCallableProperty(SetProperty = false)]
	internal DateTime NewestProcessed { get; private set; }

	public int Count => mbThreads.Count;

	public SPMicrofeedThread this[int index] => mbThreads[index];

	internal static SPMicrofeedThreadCollection ToServer(MicrofeedThreadCollection clientObj)
	{
		if (clientObj == null)
		{
			return new SPMicrofeedThreadCollection();
		}
		SPMicrofeedThreadCollection sPMicrofeedThreadCollection = new SPMicrofeedThreadCollection();
		sPMicrofeedThreadCollection.CurrentUserUnreadMentionCount = clientObj.CurrentUserUnreadMentionCount;
		sPMicrofeedThreadCollection.OldestProcessed = clientObj.OldestProcessed;
		sPMicrofeedThreadCollection.NewestProcessed = clientObj.NewestProcessed;
		SPMicrofeedThreadCollection sPMicrofeedThreadCollection2 = sPMicrofeedThreadCollection;
		foreach (MicrofeedThread item in clientObj)
		{
			sPMicrofeedThreadCollection2.Add(SPMicrofeedThread.ToServer(item));
		}
		return sPMicrofeedThreadCollection2;
	}

	internal SPMicrofeedThreadCollection(MicroBlogEntity mbThreadOwner, MicroBlogEntity mbCurrentUser)
		: this()
	{
		m_mbThreadOwner = mbThreadOwner;
		CurrentUser = mbCurrentUser;
	}

	public SPMicrofeedThreadCollection()
	{
		OldestProcessed = DateTime.MaxValue;
		NewestProcessed = DateTime.MinValue;
		mbThreads = new List<SPMicrofeedThread>();
		m_Lock = new object();
	}

	public void Add(SPMicrofeedThread mbThread)
	{
		mbThreads.Add(mbThread);
	}

	public SPMicrofeedThread At(int index)
	{
		if (index >= 0 && index < Count)
		{
			return mbThreads[index];
		}
		throw new MicrofeedException(SPMicrofeedStatusCode.InvalidItemId);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<SPMicrofeedThread> GetEnumerator()
	{
		return mbThreads.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return ((IEnumerable)mbThreads).GetEnumerator();
	}

	internal void ApplyPostDefinitions(SPMicrofeedContentFormattingOption formattingOptions = SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithPlaceHolders, bool useContentTemplateForRefs = true)
	{
		foreach (SPMicrofeedThread mbThread in mbThreads)
		{
			mbThread.ResolveUserEntities(mbThread.CurrentUser.ServiceContext);
		}
		CurrentUser.UserDictionary.LookupUserProfiles(CurrentUser.ServiceContext);
		foreach (SPMicrofeedThread mbThread2 in mbThreads)
		{
			mbThread2.UpdateThreadsForReturnToClient(formattingOptions, useContentTemplateForRefs);
		}
	}

	internal void Populate(SPMicrofeedRetrievalOptions retrievalOptions, Microsoft.Office.Server.Microfeed.SPMicrofeedContext context)
	{
		bool flag = retrievalOptions.ResultSortOrder != MicrofeedSortOrder.ModifiedTime;
		if (retrievalOptions.FeedSource == Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.PublishedFeed)
		{
			PopulatePublished(retrievalOptions);
		}
		else if (retrievalOptions.FeedSource == Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.ConsolidatedFeed)
		{
			PopulateConsolidated(retrievalOptions, context);
		}
		else
		{
			if (retrievalOptions.FeedSource != Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.CategoricalFeed)
			{
				throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorInvalidFeedRequest);
			}
			PopulateCategorical(retrievalOptions, context);
		}
		if ((retrievalOptions.IncludedTypes & MicroBlogType.ActivityEventRootPost) != MicroBlogType.None && retrievalOptions.ThreadOwner.EntityType == MicroBlogEntityType.User && AddActivityEventsToThreadCollection(retrievalOptions))
		{
			flag = true;
		}
		if (flag)
		{
			Sort(retrievalOptions.ResultSortOrder);
		}
		bool flag2 = Microsoft.Office.Server.UserProfiles.SPSocialPermissionProvider.VerifySocialTrimmingAccess();
		if (retrievalOptions.DropAllSecurityTrimmablePosts || !flag2)
		{
			if (retrievalOptions.FeedSource != Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.PublishedFeed || (!flag2 && retrievalOptions.ThreadOwner.IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No)))
			{
				RemoveAllSecurityTrimmableThreads();
			}
		}
		else if (Microsoft.Office.Server.Microfeed.SPMicrofeedSecurityTrimmer.IsSecurityTrimmerEnabled(CurrentUser))
		{
			SecurityTrimMicroFeed(retrievalOptions);
		}
		if (mbThreads.Count > retrievalOptions.ThreadCount)
		{
			mbThreads.RemoveRange(retrievalOptions.ThreadCount, checked(mbThreads.Count - retrievalOptions.ThreadCount));
		}
		ResolveThreadCollectionUsers();
		ApplyPostDefinitions(retrievalOptions.ContentFormattingOption, retrievalOptions.FeedSource != Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.PublishedFeed || !retrievalOptions.IsPublicView);
	}

	internal void ResolveThreadCollectionUsers()
	{
		using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("SPMicrofeedThreadCollection.ResolveThreadCollectionUsers ");
		int num = CurrentUser.UserDictionary.LookupUserProfiles(CurrentUser.ServiceContext);
		if (num > 0)
		{
			ResolveUserEntities(CurrentUser.ServiceContext);
		}
		sPMonitoredScope.Name += num;
	}

	private void PopulatePublished(SPMicrofeedRetrievalOptions retOptions, int? lboundId)
	{
		bool isOwner = retOptions.ThreadOwner == retOptions.CurrentUser && !retOptions.IsPublicView;
		string strQuery = CAMLRootPostQuery(isOwner, retOptions.IncludedTypes, retOptions.newerThanNullable, retOptions.olderThanNullable, lboundId);
		Microsoft.Office.Server.Microfeed.MicroBlogList publishedFeed = retOptions.ThreadOwner.GetPublishedFeed();
		IEnumerable<SPMicrofeedPost> publishedMicroBlogItems = publishedFeed.GetPublishedMicroBlogItems(retOptions, strQuery);
		if (retOptions.ThreadOwner.EntityType == MicroBlogEntityType.Site)
		{
			m_CanCurrentUserAddToThreadOwner = publishedFeed.CanUserAddToList();
		}
		else
		{
			m_CanCurrentUserAddToThreadOwner = true;
		}
		foreach (SPMicrofeedPost item in publishedMicroBlogItems)
		{
			if (mbThreads.Count >= retOptions.ThreadCount)
			{
				break;
			}
			if (!(item != null))
			{
				continue;
			}
			TrackTimeRange(item.Modified);
			if (!item.IgnoreMicrofeedPost(retOptions))
			{
				try
				{
					SPMicrofeedThread sPMicrofeedThread = new SPMicrofeedThread(retOptions);
					sPMicrofeedThread.SetRootPost(item);
					Add(sPMicrofeedThread);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1451235u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedThreadCollection.PopulatePublished  Exception:[{0}]", ex.ToString());
				}
			}
		}
	}

	private static int GetUpperBoundId()
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = "<OrderBy><FieldRef Name='ID' Ascending='FALSE'/></OrderBy>";
		sPQuery.RowLimit = 1u;
		sPQuery.ViewFields = "<FieldRef Name=\"ID\"/>";
		sPQuery.ViewFieldsOnly = true;
		sPQuery.ViewAttributes = "Scope=\"Recursive\"";
		SPQuery query = sPQuery;
		SPList publishedFeedListHelper = MBUtilities.GetPublishedFeedListHelper(SPContext.Current.Web);
		SPListItemCollection items = publishedFeedListHelper.GetItems(query);
		if (items.Count > 0)
		{
			return items[0].ID;
		}
		return 0;
	}

	private void PopulatePublishedWithThrottling(SPMicrofeedRetrievalOptions retOptions)
	{
		checked
		{
			int num = (int)SPContext.Current.Web.Site.WebApplication.MaxItemsPerThrottledOperation;
			int num2 = num - 200;
			int upperBoundId = GetUpperBoundId();
			int value = upperBoundId - num2;
			PopulatePublished(retOptions, value);
		}
	}

	private void PopulatePublished(SPMicrofeedRetrievalOptions retOptions)
	{
		using (new SPMonitoredScope("SPMicrofeedThreadCollection.PopulatePublished"))
		{
			try
			{
				PopulatePublished(retOptions, null);
			}
			catch (SPQueryThrottledException)
			{
				ULS.SendTraceTag(16868950u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "Query was throttled. Retrying with a throttling safe query.");
				PopulatePublishedWithThrottling(retOptions);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1451264u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedThreadCollection.PopulatePublished  Exception:[{0}]", ex2.ToString());
			}
		}
	}

	private static string CAMLRootPostQuery(bool isOwner, MicroBlogType microBlogType, DateTime? newerThan, DateTime? olderThan, int? lboundId)
	{
		string empty = string.Empty;
		string text = null;
		string text2 = null;
		string text3 = null;
		if (newerThan.HasValue)
		{
			text = SPUtility.CreateISO8601DateTimeFromSystemDateTime(Microsoft.Office.Server.UserProfiles.ScheduledJobHelper.ConvertFromUtcToLocal(newerThan.Value));
			text2 = string.Format(CultureInfo.InvariantCulture, "<{0}>    <FieldRef Name=\"Modified\" />    <Value IncludeTimeValue=\"TRUE\" Type=\"DateTime\">{1}</Value></{0}>", new object[2] { "Gt", text });
		}
		if (olderThan.HasValue)
		{
			text = SPUtility.CreateISO8601DateTimeFromSystemDateTime(Microsoft.Office.Server.UserProfiles.ScheduledJobHelper.ConvertFromUtcToLocal(olderThan.Value));
			string text4 = string.Format(CultureInfo.InvariantCulture, "<{0}>    <FieldRef Name=\"Modified\" />    <Value IncludeTimeValue=\"TRUE\" Type=\"DateTime\">{1}</Value></{0}>", new object[2] { "Lt", text });
			text2 = ((text2 != null) ? string.Format(CultureInfo.InvariantCulture, "<And>   {0}   {1}</And>", new object[2] { text2, text4 }) : text4);
		}
		if (lboundId.HasValue)
		{
			text3 = string.Format(CultureInfo.InvariantCulture, "<Gt>    <FieldRef Name=\"ID\" />    <Value Type=\"Integer\">{0}</Value></Gt>", new object[1] { lboundId.Value });
			if (text2 != null)
			{
				text3 = string.Format(CultureInfo.InvariantCulture, "<And>   {0}   {1}</And>", new object[2] { text2, text3 });
			}
		}
		List<string> list = new List<string>();
		if ((microBlogType & MicroBlogType.RootPost) != MicroBlogType.None)
		{
			list.Add(string.Format(CultureInfo.InvariantCulture, "<Eq>   <FieldRef Name=\"MicroBlogType\"/>   <Value Type=\"Integer\">{0}</Value></Eq>", new object[1] { 2 }));
		}
		if ((microBlogType & MicroBlogType.RefLike) != MicroBlogType.None)
		{
			list.Add(string.Format(CultureInfo.InvariantCulture, "<Eq>   <FieldRef Name=\"MicroBlogType\"/>   <Value Type=\"Integer\">{0}</Value></Eq>", new object[1] { 8 }));
		}
		if ((microBlogType & MicroBlogType.RefMention) != MicroBlogType.None)
		{
			if (!isOwner)
			{
				throw new MicrofeedException(SPMicrofeedStatusCode.Invalid_MicroBlogType_Requested);
			}
			list.Add(string.Format(CultureInfo.InvariantCulture, "<Eq>   <FieldRef Name=\"MicroBlogType\"/>   <Value Type=\"Integer\">{0}</Value></Eq>", new object[1] { 16 }));
		}
		if ((microBlogType & MicroBlogType.RefReply) != MicroBlogType.None)
		{
			list.Add(string.Format(CultureInfo.InvariantCulture, "<Eq>   <FieldRef Name=\"MicroBlogType\"/>   <Value Type=\"Integer\">{0}</Value></Eq>", new object[1] { 32 }));
		}
		checked
		{
			if (list.Count > 0)
			{
				if (list.Count == 1)
				{
					empty = list[0];
				}
				else
				{
					string text5 = string.Empty;
					for (int i = 0; i < list.Count; i++)
					{
						text5 = ((i != 0) ? string.Format(CultureInfo.InvariantCulture, "<Or>   {0}   {1}</Or>", new object[2]
						{
							list[i],
							text5
						}) : string.Format(CultureInfo.InvariantCulture, "<Or>   {0}   {1}</Or>", new object[2]
						{
							list[i],
							list[++i]
						}));
					}
					empty = text5;
				}
				if (text3 != null)
				{
					return string.Format(CultureInfo.InvariantCulture, "<Where>    <And>       {0}       {1}    </And></Where><OrderBy>    <FieldRef Name=\"Modified\" Ascending=\"False\" /></OrderBy><RowLimit>20</RowLimit>", new object[2] { text3, empty });
				}
				if (string.IsNullOrWhiteSpace(text2))
				{
					return string.Format(CultureInfo.InvariantCulture, "<Where>{0}</Where><OrderBy>    <FieldRef Name=\"Modified\" Ascending=\"False\" /></OrderBy><RowLimit>20</RowLimit>", new object[1] { empty });
				}
				return string.Format(CultureInfo.InvariantCulture, "<Where>    <And>       {0}       {1}    </And></Where><OrderBy>    <FieldRef Name=\"Modified\" Ascending=\"False\" /></OrderBy><RowLimit>20</RowLimit>", new object[2] { text2, empty });
			}
			throw new MicrofeedException(SPMicrofeedStatusCode.Invalid_MicroBlogType_Requested);
		}
	}

	private void PopulateConsolidated(SPMicrofeedRetrievalOptions retOptions, Microsoft.Office.Server.Microfeed.SPMicrofeedContext context)
	{
		using (new SPMonitoredScope("SPMicrofeedThreadCollection.PopulateConsolidated"))
		{
			try
			{
				SPMicrofeedPost sPMicrofeedPost = null;
				SPMicrofeedThread sPMicrofeedThread = new SPMicrofeedThread(retOptions);
				Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults publishedItems = m_mbThreadOwner.GetConsolidatedFeed(CurrentUser, context.ServiceContext).GetPublishedItems(retOptions);
				if (publishedItems.OldestProcessed.HasValue)
				{
					OldestProcessed = publishedItems.OldestProcessed.Value;
				}
				if (publishedItems.NewestProcessed.HasValue)
				{
					NewestProcessed = publishedItems.NewestProcessed.Value;
				}
				if (publishedItems.Participants != null && publishedItems.Participants.Count > 0)
				{
					CurrentUser.UserDictionary.BulkResolveProfiles(publishedItems.Participants, context.ServiceContext);
				}
				if (publishedItems.SocialGraph != null && publishedItems.SocialGraph.Count > 0)
				{
					CurrentUser.UserDictionary.BulkAddSocialGraphCacheIdentifiers(publishedItems.SocialGraph);
				}
				FollowedCounts.AddRange(publishedItems.FollowedCounts);
				Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection consolidatedFeed = publishedItems.ConsolidatedFeed;
				foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntry item in consolidatedFeed)
				{
					if (item.MicroBlogType == 0 || ((uint)retOptions.IncludedTypes & (uint)item.MicroBlogType) == 0)
					{
						continue;
					}
					if (retOptions.newerThanNullable.HasValue)
					{
						DateTime value = retOptions.newerThanNullable.Value;
						if (item.EntryModifiedUtcTime < value)
						{
							continue;
						}
					}
					if (retOptions.olderThanNullable.HasValue)
					{
						DateTime value2 = retOptions.olderThanNullable.Value;
						if (item.EntryModifiedUtcTime > value2)
						{
							continue;
						}
					}
					if (retOptions.PostDefinitionFilter != null && retOptions.PostDefinitionFilter.Count > 0)
					{
						string definitionName = retOptions.CurrentUser.PostDefinitionManager.GetDefinitionName(item.MicroBlogDefinitionId);
						if (!retOptions.PostDefinitionFilter.Contains(definitionName))
						{
							continue;
						}
					}
					try
					{
						sPMicrofeedPost = Microsoft.Office.Server.Microfeed.MicroBlogFeedCache.GetMicroBlogPost(retOptions, item);
						if (mbThreads.Count < retOptions.ThreadCount || !retOptions.DropAllSecurityTrimmablePosts)
						{
							if (sPMicrofeedPost != null && !sPMicrofeedPost.IgnoreMicrofeedPost(retOptions))
							{
								sPMicrofeedThread = new SPMicrofeedThread(retOptions);
								sPMicrofeedThread.SetRootPost(sPMicrofeedPost);
								mbThreads.Add(sPMicrofeedThread);
							}
							continue;
						}
						break;
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1451265u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedThreadCollection.PopulateConsolidated  Exception:[{0}]", ex.ToString());
					}
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(2486986u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedThreadCollection.PopulateConsolidated  Exception:[{0}]", ex2.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorFetchingConsolidatedFeed, ex2);
			}
		}
	}

	private void PopulateCategorical(SPMicrofeedRetrievalOptions retOptions, Microsoft.Office.Server.Microfeed.SPMicrofeedContext context)
	{
		using (new SPMonitoredScope("SPMicrofeedThreadCollection.PopulateCategorical"))
		{
			try
			{
				SPMicrofeedPost sPMicrofeedPost = null;
				SPMicrofeedThread sPMicrofeedThread = new SPMicrofeedThread(retOptions);
				Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults publishedItems = m_mbThreadOwner.GetConsolidatedFeed(CurrentUser).GetPublishedItems(retOptions);
				if (publishedItems.OldestProcessed.HasValue)
				{
					OldestProcessed = publishedItems.OldestProcessed.Value;
				}
				if (publishedItems.NewestProcessed.HasValue)
				{
					NewestProcessed = publishedItems.NewestProcessed.Value;
				}
				if (publishedItems.Participants != null && publishedItems.Participants.Count > 0)
				{
					CurrentUser.UserDictionary.BulkResolveProfiles(publishedItems.Participants, context.ServiceContext);
				}
				if (publishedItems.SocialGraph != null && publishedItems.SocialGraph.Count > 0)
				{
					CurrentUser.UserDictionary.BulkAddSocialGraphCacheIdentifiers(publishedItems.SocialGraph);
				}
				Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection consolidatedFeed = publishedItems.ConsolidatedFeed;
				foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntry item in consolidatedFeed)
				{
					sPMicrofeedPost = Microsoft.Office.Server.Microfeed.MicroBlogFeedCache.GetMicroBlogPost(retOptions, item);
					if (sPMicrofeedPost != null && !sPMicrofeedPost.IgnoreMicrofeedPost(retOptions) && ((sPMicrofeedPost.MicroBlogType & MicroBlogType.RefPosts) == 0 || !(sPMicrofeedPost.Author == CurrentUser)))
					{
						sPMicrofeedThread = new SPMicrofeedThread(retOptions);
						sPMicrofeedThread.SetRootPost(sPMicrofeedPost);
						mbThreads.Add(sPMicrofeedThread);
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2486987u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedThreadCollection.PopulateCategorical  Exception:[{0}]", ex.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorFetchingCategoricalFeed, ex);
			}
		}
	}

	internal void ResolveUserEntities(SPServiceContext callerContext)
	{
		if (mbThreads.Count <= 0)
		{
			return;
		}
		foreach (SPMicrofeedThread mbThread in mbThreads)
		{
			mbThread.ResolveUserEntities(callerContext);
		}
	}

	internal void Sort(MicrofeedSortOrder sortOrder)
	{
		if (mbThreads.Count > 0)
		{
			if (sortOrder == MicrofeedSortOrder.CreatedTime)
			{
				mbThreads.Sort(CompareThreadsByCreatedTime);
			}
			else
			{
				mbThreads.Sort(CompareThreadsByModifiedTime);
			}
		}
	}

	private static int CompareThreadsByModifiedTime(SPMicrofeedThread x, SPMicrofeedThread y)
	{
		return y.RootPost.Modified.CompareTo(x.RootPost.Modified);
	}

	private static int CompareThreadsByCreatedTime(SPMicrofeedThread x, SPMicrofeedThread y)
	{
		return y.RootPost.Created.CompareTo(x.RootPost.Created);
	}

	private bool AddActivityEventsToThreadCollection(SPMicrofeedRetrievalOptions retOptions)
	{
		bool result = false;
		using (new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "SPMicrofeedThreadCollection.AddActivityEventsToThreadCollection {1} {0} Feed", new object[2]
		{
			Enum.GetName(typeof(Microsoft.Office.Server.Microfeed.MicroBlogItemRepository), retOptions.FeedSource),
			(retOptions.ThreadOwner.Identifier == retOptions.CurrentUser.Identifier) ? "my" : "their"
		})))
		{
			try
			{
				Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = null;
				userProfileApplicationProxy = ((!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.FetchUserProfileIsSelf)) ? Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(MBUtilities.GetContext(null)) : Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(MBUtilities.GetContext(retOptions.CurrentUser.ServiceContext)));
				if (userProfileApplicationProxy.GetMigrateO14ActivitiesEnabled(retOptions.ThreadOwner.PartitionID))
				{
					ActivityManager activityManager = new ActivityManager();
					activityManager.FeedToGet = Microsoft.Office.Server.ActivityFeed.FeedType.ActivityFeed;
					ActivityEventsCollection activityEventsCollection = ((retOptions.FeedSource == Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.PublishedFeed) ? ((!retOptions.newerThanNullable.HasValue) ? activityManager.GetActivitiesByUser(retOptions.ThreadOwner.RecordID, retOptions.ThreadOwner.AccountName, activityManager.MinEventTime, retOptions.ThreadCount) : activityManager.GetActivitiesByUser(retOptions.ThreadOwner.RecordID, retOptions.ThreadOwner.AccountName, retOptions.newerThanNullable.Value, retOptions.ThreadCount)) : ((!retOptions.newerThanNullable.HasValue) ? activityManager.GetActivitiesForMe(retOptions.ThreadCount) : activityManager.GetActivitiesForMe(retOptions.newerThanNullable.Value, retOptions.ThreadCount)));
					SPMicrofeedPostOptions sPMicrofeedPostOptions = new SPMicrofeedPostOptions();
					sPMicrofeedPostOptions.DefinitionName = "Microsoft.SharePoint.Microfeed.O14ActivityFeedEvent";
					sPMicrofeedPostOptions.PostType = MicroBlogType.ActivityEventRootPost;
					foreach (ActivityEvent item in activityEventsCollection)
					{
						TrackTimeRange(item.LastUpdateTime);
						ActivityType activityType = activityManager.ActivityTypes[item.ActivityTypeId];
						ActivityTemplate activityTemplate = activityType.ActivityTemplates[ActivityTemplatesCollection.CreateKey(item.IsRolledUp)];
						if (retOptions.FeedSource == Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.PublishedFeed)
						{
							sPMicrofeedPostOptions.CurrentUser = retOptions.ThreadOwner;
							sPMicrofeedPostOptions.CurrentUser.PostDefinitionManager = retOptions.CurrentUser.PostDefinitionManager;
						}
						else
						{
							sPMicrofeedPostOptions.CurrentUser = CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(item.Publisher.AccountName, Microsoft.Office.Server.Microfeed.Lookup.Deferred, retOptions.CurrentUser.ServiceContext);
							sPMicrofeedPostOptions.CurrentUser.PostDefinitionManager = retOptions.CurrentUser.PostDefinitionManager;
						}
						sPMicrofeedPostOptions.Content = item.SimpleSerializeTemplate(item.SimpleApplyTemplate(activityTemplate.TitleDisplayFormat, Microsoft.Office.Server.ActivityFeed.ContentType.Html, allowCustomFormat: false), Microsoft.Office.Server.ActivityFeed.ContentType.Html, allowCustomFormat: false);
						sPMicrofeedPostOptions.ThreadOwner = sPMicrofeedPostOptions.CurrentUser;
						SPMicrofeedPost sPMicrofeedPost = new SPMicrofeedPost(sPMicrofeedPostOptions);
						if (!sPMicrofeedPost.IgnoreMicrofeedPost(retOptions))
						{
							sPMicrofeedPost.Created = item.CreationTime;
							sPMicrofeedPost.Modified = item.LastUpdateTime;
							SPMicrofeedThread sPMicrofeedThread = new SPMicrofeedThread(retOptions);
							sPMicrofeedThread.SetRootPost(sPMicrofeedPost);
							Add(sPMicrofeedThread);
							result = true;
							SPUserEngagement.WriteLog("RequestSocialUsingActivityFeedMigrateO14ActivitiesEnabled");
						}
					}
				}
			}
			catch (MicrofeedException)
			{
				throw;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(2486988u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedThreadCollection.AddActivityEventsToThreadCollection  Exception:[{0}]", ex2.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorFetchingActivityFeed, ex2);
			}
		}
		return result;
	}

	private void TrackTimeRange(DateTime value)
	{
		if (value < OldestProcessed)
		{
			OldestProcessed = value;
		}
		if (value > NewestProcessed)
		{
			NewestProcessed = value;
		}
	}

	internal void SecurityTrimMicroFeed(SPMicrofeedRetrievalOptions retrievalOptions)
	{
		using (new SPMonitoredScope("SPMicrofeedThreadCollection.SecurityTrimMicroFeed.TopLevel"))
		{
			try
			{
				if (retrievalOptions.FeedSource == Microsoft.Office.Server.Microfeed.MicroBlogItemRepository.PublishedFeed && retrievalOptions.ThreadOwner.IsSite(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
				{
					ULS.SendTraceTag(2486623u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedThreadCollection.SecurityTrimMicroFeed: Content is SiteFeed: Skipping Security Trimming");
					return;
				}
				if (CurrentUser.EntityType == MicroBlogEntityType.User)
				{
					CurrentUser.SecurityTrimMicroFeed(mbThreads, retrievalOptions);
					return;
				}
				ULS.SendTraceTag(2123167u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "SPMicrofeedThreadCollection.SecurityTrimMicroFeed: EntityType = [{0}] is Not eligible for Security Trimming", CurrentUser.EntityType.ToString());
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1419395u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedThreadCollection.SecurityTrimMicroFeed(): SecurityTrimThreads Exception = [{0}]", ex.ToString());
				throw;
			}
		}
	}

	internal void RemoveAllSecurityTrimmableThreads()
	{
		using (new SPMonitoredScope("SPMicrofeedThreadCollection.RemoveAllSecurityTrimmableThreads"))
		{
			try
			{
				Microsoft.Office.Server.Microfeed.SPMicrofeedSecurityTrimmer.RemoveAllSecurityTrimmableThreads(ref mbThreads);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2115215u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedThreadCollection.RemoveAllSecurityTrimmableThreads: Exception = [{0}]", ex.ToString());
				throw;
			}
		}
	}
}
