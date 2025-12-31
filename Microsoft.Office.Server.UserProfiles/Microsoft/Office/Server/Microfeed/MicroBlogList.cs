using System;
using System.Collections.Generic;
using System.Globalization;
using System.Net;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class MicroBlogList
{
	private MicroBlogEntity m_mbEntity;

	internal MicroBlogList(MicroBlogEntity mbEntity)
	{
		m_mbEntity = mbEntity;
	}

	internal void DeleteMicroBlogItem(int mbPostID, bool fElevate)
	{
		using (new SPMonitoredScope(" MicroBlog - Deleting Post : MBL.DeleteMicroBlogItem"))
		{
			try
			{
				Microsoft.Office.Server.Microfeed.SPMicrofeedData microfeedDataItem = GetMicrofeedDataItem(mbPostID, fElevate);
				microfeedDataItem.Delete();
				ULS.SendTraceTag(2159104u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroBlogList.DeleteMicroBlogItem deleted successfully");
			}
			catch (UnauthorizedAccessException ex)
			{
				ULS.SendTraceTag(788102u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogList.DeleteMicroBlogItem InsufficientPermissions Exception:[{0}]", ex.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.InsufficientPermissions, ex);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(635235u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogList.DeleteMicroBlogItem Exception:[{0}]", ex2.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.MicroBlogList_Error_ExecutingQuery, ex2);
			}
		}
	}

	internal void DeleteMicroBlogItems(string strQuery, bool fElevate)
	{
		using (new SPMonitoredScope(" MicroBlog - Deleting Post : MBL.DeleteMicroBlogItems"))
		{
			try
			{
				using Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper sPMicrofeedStoreContextWrapper = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper();
				Microsoft.Office.Server.Microfeed.SPMicrofeedDataQuery sPMicrofeedDataQuery = new Microsoft.Office.Server.Microfeed.SPMicrofeedDataQuery();
				sPMicrofeedDataQuery.Query = strQuery;
				sPMicrofeedDataQuery.ViewFields = Microsoft.Office.Server.Microfeed.MicrofeedConstants.FieldList_Delete;
				sPMicrofeedDataQuery.IncludePrivateData = fElevate;
				Microsoft.Office.Server.Microfeed.SPMicrofeedDataQuery query = sPMicrofeedDataQuery;
				Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier storeIdentifier = new Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier(m_mbEntity);
				Microsoft.Office.Server.Microfeed.SPMicrofeedDataCollection sPMicrofeedDataCollection = sPMicrofeedStoreContextWrapper.Store.Query(storeIdentifier, query);
				sPMicrofeedDataCollection.DeleteAll();
			}
			catch (UnauthorizedAccessException ex)
			{
				ULS.SendTraceTag(788103u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogList.DeleteMicroBlogItems InsufficientPermissions Exception:[{0}]", ex.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.InsufficientPermissions, ex);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(635264u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogList.DeleteMicroBlogItems Exception:[{0}]", ex2.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.MicroBlogList_Error_ExecutingQuery, ex2);
			}
		}
	}

	private bool RunElevatedOnRetrieval(SPMicrofeedRetrievalOptions retOptions)
	{
		if (m_mbEntity.EntityType == MicroBlogEntityType.User && m_mbEntity != retOptions.CurrentUser && (retOptions.IncludedTypes.HasFlag(MicroBlogType.RefLike) || retOptions.IncludedTypes.HasFlag(MicroBlogType.RefMention) || retOptions.IncludedTypes.HasFlag(MicroBlogType.RefReply)))
		{
			return true;
		}
		return false;
	}

	internal bool CanUserAddToList()
	{
		using Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper sPMicrofeedStoreContextWrapper = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper();
		return sPMicrofeedStoreContextWrapper.Store.CanUserAccessStore(m_mbEntity.PersonalURI.AbsoluteUri, SPBasePermissions.AddListItems);
	}

	internal List<SPMicrofeedPost> GetPublishedMicroBlogItems(SPMicrofeedRetrievalOptions retOptions, string strQuery, string[] viewFields = null)
	{
		List<SPMicrofeedPost> list = new List<SPMicrofeedPost>();
		if (viewFields == null)
		{
			viewFields = Microsoft.Office.Server.Microfeed.MicrofeedConstants.FieldList_Default;
		}
		using (new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, " MicroBlog - Fetching Post : MBL.GetPublishedMicroBlogItems (Count = {0}", new object[1] { retOptions.ThreadCount })))
		{
			try
			{
				using Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper sPMicrofeedStoreContextWrapper = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper();
				Microsoft.Office.Server.Microfeed.SPMicrofeedDataQuery sPMicrofeedDataQuery = new Microsoft.Office.Server.Microfeed.SPMicrofeedDataQuery();
				sPMicrofeedDataQuery.Query = strQuery;
				sPMicrofeedDataQuery.ViewFields = viewFields;
				sPMicrofeedDataQuery.ItemLimit = checked((uint)retOptions.ThreadCount);
				sPMicrofeedDataQuery.ViewFieldsOnly = false;
				sPMicrofeedDataQuery.IncludePrivateData = RunElevatedOnRetrieval(retOptions);
				Microsoft.Office.Server.Microfeed.SPMicrofeedDataQuery query = sPMicrofeedDataQuery;
				Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier storeIdentifier = new Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier(m_mbEntity);
				Microsoft.Office.Server.Microfeed.SPMicrofeedDataCollection sPMicrofeedDataCollection = sPMicrofeedStoreContextWrapper.Store.Query(storeIdentifier, query);
				if (sPMicrofeedDataCollection.Count > 0 && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SiteFeedRTsReduction) && retOptions.CurrentUser.IsIdentifierEmptyOrPlaceholder())
				{
					bool setAsSelfForPrivateProfileOperation = retOptions.CurrentUser.SetAsSelfForPrivateProfileOperation;
					retOptions.CurrentUser.SetAsSelfForPrivateProfileOperation = true;
					retOptions.CurrentUser.EnsureProfileIsFullIfCurrentUser();
					retOptions.CurrentUser.SetAsSelfForPrivateProfileOperation = setAsSelfForPrivateProfileOperation;
				}
				foreach (Microsoft.Office.Server.Microfeed.SPMicrofeedData item in sPMicrofeedDataCollection)
				{
					if ((retOptions.IncludedTypes & item.ItemType) == 0)
					{
						continue;
					}
					if (retOptions.PostDefinitionFilter != null && retOptions.PostDefinitionFilter.Count > 0)
					{
						string definitionName = retOptions.CurrentUser.PostDefinitionManager.GetDefinitionName(item.DefinitionId);
						if (!retOptions.PostDefinitionFilter.Contains(definitionName))
						{
							continue;
						}
					}
					try
					{
						SPMicrofeedPost sPMicrofeedPost = new SPMicrofeedPost(retOptions, item);
						if (sPMicrofeedPost != null && !sPMicrofeedPost.IgnoreMicrofeedPost(retOptions))
						{
							list.Add(sPMicrofeedPost);
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1070176u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogList.GetPublishedMicroBlogItems  Exception:[{0}]", ex.ToString());
					}
				}
				return list;
			}
			catch (SPQueryThrottledException ex2)
			{
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.PublishedFeedThrottlingWorkaround))
				{
					ULS.SendExceptionTag(16868949u, ULSCat.msoulscat_SPS_Microfeeds, ex2, "Query was throttled. Bubbling the exception.");
					throw;
				}
				throw new MicrofeedException(SPMicrofeedStatusCode.MicroBlogList_Error_ExecutingQuery, ex2);
			}
			catch (UnauthorizedAccessException ex3)
			{
				ULS.SendTraceTag(788104u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogList.GetPublishedMicroBlogItems  Exception:[{0}]", ex3.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.InsufficientPermissions, ex3);
			}
			catch (Exception ex4)
			{
				ULS.SendTraceTag(635265u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogList.GetPublishedMicroBlogItems Exception:[{0}]", ex4.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.MicroBlogList_Error_ExecutingQuery, ex4);
			}
		}
	}

	internal static Microsoft.Office.Server.Microfeed.SPMicrofeedDataCollection ExecuteRepopulationCamlQuery(Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier targetIdentifier, int microBlogPostTTLDays)
	{
		checked
		{
			using Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper sPMicrofeedStoreContextWrapper = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper();
			string query = string.Format(CultureInfo.InvariantCulture, "<Where><And><And><And><Neq><FieldRef Name=\"MicroBlogType\"/><Value Type=\"Integer\">{0}</Value></Neq><Neq><FieldRef Name=\"MicroBlogType\"/><Value Type=\"Integer\">{1}</Value></Neq></And><Neq><FieldRef Name=\"MicroBlogType\"/><Value Type=\"Integer\">{2}</Value></Neq></And><And><IsNotNull><FieldRef Name=\"MicroBlogType\"/></IsNotNull><Gt><FieldRef Name=\"Modified\"/><Value Type=\"DateTime\"><Today OffsetDays=\"{3}\" /></Value></Gt></And></And></Where><OrderBy><FieldRef Name=\"Modified\" Ascending=\"False\"/></OrderBy>", 4, 16, 1, microBlogPostTTLDays * -1);
			Microsoft.Office.Server.Microfeed.SPMicrofeedDataQuery sPMicrofeedDataQuery = new Microsoft.Office.Server.Microfeed.SPMicrofeedDataQuery();
			sPMicrofeedDataQuery.Query = query;
			sPMicrofeedDataQuery.ItemLimit = (uint)Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxCacheItemsPerEntity;
			sPMicrofeedDataQuery.ViewFields = Microsoft.Office.Server.Microfeed.MicrofeedConstants.FieldList_Default;
			sPMicrofeedDataQuery.ViewFieldsOnly = false;
			Microsoft.Office.Server.Microfeed.SPMicrofeedDataQuery query2 = sPMicrofeedDataQuery;
			return sPMicrofeedStoreContextWrapper.Store.Query(targetIdentifier, query2, appOnly: true);
		}
	}

	private static Microsoft.Office.Server.Microfeed.MicrofeedData CreateRefPost(Microsoft.Office.Server.Microfeed.MicrofeedData mbPostData, MicroBlogEntity ownerEntity, SPMFPDManager defMgr, bool refTag)
	{
		int num = checked(refTag ? ((int)defMgr.GetMicrofeedPostDefinition("Microsoft.SharePoint.Microfeed.ReferenceTagPost").DefinitionId) : ((int)defMgr.GetMicrofeedPostDefinition("Microsoft.SharePoint.Microfeed.InternalReferencePost").DefinitionId));
		Guid guid = Guid.NewGuid();
		Microsoft.Office.Server.Microfeed.MicrofeedData microfeedData = new Microsoft.Office.Server.Microfeed.MicrofeedData();
		microfeedData.MicroBlogType = (refTag ? 128 : 256);
		microfeedData.UniqueID = guid;
		microfeedData.RootPostUniqueID = guid;
		microfeedData.RootPostOwnerID = ownerEntity.Identifier;
		microfeedData.PostID = num;
		microfeedData.RootPostID = num;
		microfeedData.DefinitionID = num;
		microfeedData.ReferenceID = mbPostData.ReferenceID;
		microfeedData.AuthorID = (refTag ? ownerEntity.Identifier : mbPostData.AuthorID);
		microfeedData.Created = mbPostData.Created;
		microfeedData.Modified = mbPostData.Created;
		microfeedData.EntrySecondaryData1 = mbPostData;
		return microfeedData;
	}

	internal static Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection GetMicroBlogPostsForRePopulation(SPServiceContext context, Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, TimeSpan feedCacheTTL, out DateTime? lastDeleted)
	{
		using (new SPMonitoredScope("MicroBlogList.GetMicroBlogPostsForRePopulation "))
		{
			if (context == null)
			{
				throw new ArgumentNullException("context");
			}
			if (entity == null)
			{
				throw new ArgumentNullException("entity");
			}
			if (string.IsNullOrWhiteSpace(entity.ParentWebUrl))
			{
				ULS.SendTraceTag(2418772u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MicroBlogList.GetMicroBlogPostsForRePopulation() entity does not have a valid ParentWebUrl");
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.Social_ArgumentException_Empty), "entity.ParentWebUrl");
			}
			lastDeleted = null;
			Uri uri = MBUtilities.StringToUri(entity.ParentWebUrl);
			int num = 0;
			int num2 = 0;
			int num3 = 0;
			int num4 = 0;
			int num5 = 0;
			int num6 = 0;
			int days = feedCacheTTL.Days;
			Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection feedCacheEntryCollection = new Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection();
			try
			{
				Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier targetIdentifier = new Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier(entity);
				Microsoft.Office.Server.Microfeed.SPMicrofeedDataCollection sPMicrofeedDataCollection = ExecuteRepopulationCamlQuery(targetIdentifier, days);
				lastDeleted = sPMicrofeedDataCollection.LastItemDeletedDate;
				Microsoft.Office.Server.FeedCache.FeedCacheEntry feedCacheEntry = null;
				Microsoft.Office.Server.Microfeed.MicrofeedData rollUpPost = null;
				SPMFPDefinition sPMFPDefinition = null;
				SPMFPDManager sPMFPDManager = new SPMFPDManager(context);
				Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(context);
				string mySitePortalUrl = proxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, context);
				MicroBlogEntity microBlogEntity = new MicroBlogEntity(entity.SiteID, entity.WebID, entity.ListOrUniqueID, entity.PartitionID);
				microBlogEntity.EntityType = (MicroBlogEntityType)entity.EntityType;
				microBlogEntity.MySiteHostUrl = mySitePortalUrl;
				MicroBlogEntity microBlogEntity2 = microBlogEntity;
				MicroBlogEntity microBlogEntity3 = new MicroBlogEntity(Microsoft.Office.Server.Microfeed.MicrofeedConstants.CompanyFeedTagGuid, "CompanyFeed", microBlogEntity2);
				checked
				{
					int num7 = (int)sPMFPDManager.GetMicrofeedPostDefinition("Microsoft.SharePoint.Microfeed.UserPost").DefinitionId;
					foreach (Microsoft.Office.Server.Microfeed.SPMicrofeedData item in sPMicrofeedDataCollection)
					{
						Microsoft.Office.Server.Microfeed.MicrofeedData microfeedData = new Microsoft.Office.Server.Microfeed.MicrofeedData(item);
						num++;
						sPMFPDefinition = sPMFPDManager.GetMicrofeedPostDefinition(microfeedData.DefinitionID);
						if (sPMFPDefinition == null || !sPMFPDefinition.PersistToCache)
						{
							continue;
						}
						if (sPMFPDefinition.DefinitionName.Equals("Microsoft.SharePoint.Microfeed.ColleagueFollowing", StringComparison.OrdinalIgnoreCase))
						{
							CreateColleagueFollowingRollUpCacheEntry(microfeedData, ref rollUpPost);
						}
						else
						{
							feedCacheEntry = SPMicrofeedPost.FeedCacheEntry(microfeedData, null);
							feedCacheEntryCollection.Add(entity, feedCacheEntry);
							num2++;
							if (entity.EntityType == Microsoft.Office.Server.FeedCache.FeedCacheEntityType.User && microfeedData.DefinitionID == num7)
							{
								Microsoft.Office.Server.Microfeed.MicrofeedData postData = CreateRefPost(microfeedData, microBlogEntity3, sPMFPDManager, refTag: false);
								feedCacheEntryCollection.Add(microBlogEntity3.FeedCacheEntity(), SPMicrofeedPost.FeedCacheEntry(postData, entity));
								num4++;
							}
							Microsoft.Office.Server.Microfeed.MBCProcessor mBCProcessor = new Microsoft.Office.Server.Microfeed.MBCProcessor(microfeedData, microBlogEntity2);
							foreach (MicroBlogEntity microBlogEntity4 in mBCProcessor.MicroBlogEntities)
							{
								if (microBlogEntity4.EntityType == MicroBlogEntityType.Tag)
								{
									Microsoft.Office.Server.Microfeed.MicrofeedData postData2 = CreateRefPost(microfeedData, microBlogEntity4, sPMFPDManager, refTag: true);
									feedCacheEntryCollection.Add(microBlogEntity4.FeedCacheEntity(), SPMicrofeedPost.FeedCacheEntry(postData2, entity, microBlogEntity4));
									num5++;
								}
							}
						}
						if (feedCacheEntry != null && !string.IsNullOrWhiteSpace(feedCacheEntry.RefEntityId) && !string.IsNullOrWhiteSpace(feedCacheEntry.RefEntryId))
						{
							num3++;
						}
					}
					if (rollUpPost != null)
					{
						Microsoft.Office.Server.FeedCache.FeedCacheEntry entry = SPMicrofeedPost.FeedCacheEntry(rollUpPost, null);
						feedCacheEntryCollection.Add(entity, entry);
						num6++;
					}
				}
			}
			catch (SPUpgradeException ex)
			{
				ULS.SendTraceTag(788106u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroBlogList.GetMicroBlogPostsForRePopulation {0} feed repop skipped due to Exception:[{1}]", uri.AbsoluteUri, ex.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.MicroBlogList_Error_ExecutingQuery, ex);
			}
			catch (WebException ex2)
			{
				ULS.SendTraceTag(2446475u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "MicroBlogList.GetMicroBlogPostsForRePopulation {0} temporary network-related failure Exception:[{1}]", uri.AbsoluteUri, ex2.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.MicroBlogList_Error_ExecutingQuery, ex2);
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(788105u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogList.GetMicroBlogPostsForRePopulation {0} permanent failure Exception:[{1}]", uri.AbsoluteUri, ex3.ToString());
			}
			ULS.SendTraceTag(2396374u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "MicroBlogList.GetMicroBlogPostsForRePopulation {0} Repop query returns {1} items, created {2} entity posts, {3} co-feed posts, {4} reply ref-posts, {5} tag ref-posts, {6} rollup-posts, total {7} cache entries", uri.AbsoluteUri, num, num2, num4, num3, num5, num6, feedCacheEntryCollection.Count);
			return feedCacheEntryCollection;
		}
	}

	private static void CreateColleagueFollowingRollUpCacheEntry(Microsoft.Office.Server.Microfeed.MicrofeedData mbPost, ref Microsoft.Office.Server.Microfeed.MicrofeedData rollUpPost)
	{
		checked
		{
			if (rollUpPost == null)
			{
				rollUpPost = mbPost;
				rollUpPost.UniqueID = Guid.Parse("92BFF0DF6DF748EF8AD9D93788CB7C6E");
				rollUpPost.RootPostUniqueID = Guid.Parse("92BFF0DF6DF748EF8AD9D93788CB7C6E");
			}
			else if (!string.IsNullOrWhiteSpace(mbPost.PeopleList) && !string.IsNullOrWhiteSpace(rollUpPost.PeopleList) && !rollUpPost.PeopleList.Contains(mbPost.PeopleList))
			{
				rollUpPost.PeopleList += mbPost.PeopleList;
				rollUpPost.PeopleCount++;
			}
		}
	}

	internal static Microsoft.Office.Server.Microfeed.SPMicrofeedData GetMicrofeedDataItem(Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier itemId, bool forUpdate = false)
	{
		using (new SPMonitoredScope("MicroBlogList.GetMicrofeedDataItem()"))
		{
			using Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper sPMicrofeedStoreContextWrapper = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper();
			using (sPMicrofeedStoreContextWrapper.Store.ForceElevationContext(forUpdate))
			{
				return sPMicrofeedStoreContextWrapper.Store.GetItem(itemId, forUpdate);
			}
		}
	}

	internal Microsoft.Office.Server.Microfeed.SPMicrofeedData GetMicrofeedDataItem(int mbItemID, bool forUpdate = false)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier itemId = new Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier(m_mbEntity, Guid.Empty, mbItemID);
		return GetMicrofeedDataItem(itemId, forUpdate);
	}

	internal SPMicrofeedPost GetMicrofeedPost(SPMicrofeedRetrievalOptions retOptions, int mbItemID, bool forUpdate = false)
	{
		using (new SPMonitoredScope("MicroBlogList.GetPublishedMicroBlogItem()"))
		{
			try
			{
				Microsoft.Office.Server.Microfeed.SPMicrofeedData microfeedDataItem = GetMicrofeedDataItem(mbItemID, forUpdate);
				return new SPMicrofeedPost(retOptions, microfeedDataItem);
			}
			catch (UnauthorizedAccessException ex)
			{
				ULS.SendTraceTag(788107u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogList.GetPublishedMicroBlogItem InsufficientPermissions, ItemId : {0}, Exception:[{1}]", mbItemID, ex.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.InsufficientPermissions, ex);
			}
			catch (MicrofeedException ex2)
			{
				ULS.SendTraceTag(2479687u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogPost.GetPublishedMicroBlogItem. Item Id :{0}, Exception:[{1}]", mbItemID, ex2.ToString());
				if (ex2.Status == SPMicrofeedStatusCode.InsufficientPermissions)
				{
					throw;
				}
				throw new MicrofeedException(SPMicrofeedStatusCode.MicroBlogList_Error_FetchingItem, ex2);
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(635266u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogPost.GetPublishedMicroBlogItem. Item Id :{0}, Exception:[{1}]", mbItemID, ex3.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.MicroBlogList_Error_FetchingItem, ex3);
			}
		}
	}

	internal Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList GetLikers(int mbItemID, int nMax = 0)
	{
		using (new SPMonitoredScope("MicroBlogList.GetLikers()"))
		{
			try
			{
				Microsoft.Office.Server.Microfeed.SPMicrofeedData microfeedDataItem = GetMicrofeedDataItem(mbItemID);
				if (microfeedDataItem != null)
				{
					return new Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList(microfeedDataItem.GetLikers(nMax));
				}
				return new Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList();
			}
			catch (UnauthorizedAccessException ex)
			{
				ULS.SendTraceTag(2364430u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogList.GetLikers InsufficientPermissions, ItemId : {0}, Exception:[{1}]", mbItemID, ex.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.InsufficientPermissions, ex);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(2364431u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogPost.GetLikers. Item Id :{0}, Exception:[{1}]", mbItemID, ex2.ToString());
				throw new MicrofeedException(SPMicrofeedStatusCode.MicroBlogList_Error_FetchingItem, ex2);
			}
		}
	}
}
