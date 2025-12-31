using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using System.Security.Principal;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.UserProfiles.Cache;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

internal class SPMicrofeedFeedCacheService
{
	private Microsoft.Office.Server.Administration.UserProfileApplication m_UPA;

	private Microsoft.Office.Server.FeedCache.FeedCacheImplementation m_FeedCache;

	internal Microsoft.Office.Server.Administration.UserProfileApplication UPA => m_UPA;

	internal Microsoft.Office.Server.FeedCache.FeedCacheImplementation FeedCache
	{
		get
		{
			if (m_FeedCache == null)
			{
				m_FeedCache = new Microsoft.Office.Server.FeedCache.FeedCacheImplementation(m_UPA);
			}
			return m_FeedCache;
		}
	}

	internal SPMicrofeedFeedCacheService(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_UPA = userProfileApplicationProxy.UserProfileApplication;
		if (null == m_UPA)
		{
			throw new ArgumentNullException("userProfileApplicationProxy.UserProfileApplication");
		}
	}

	internal SPMicrofeedFeedCacheService(Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication)
	{
		if (null == userProfileApplication)
		{
			throw new ArgumentNullException("userProfileApplication");
		}
		m_UPA = userProfileApplication;
	}

	internal static Microsoft.Office.Server.UserProfiles.Cache.UserData GetMiniUserProfile(string profileIdentifier, Guid partitionID, MicrofeedLookupUserProfile lookupBy = MicrofeedLookupUserProfile.ByAccountName)
	{
		if (string.IsNullOrEmpty(profileIdentifier))
		{
			throw new ArgumentNullException("profileIdentifier");
		}
		using (new SPMonitoredScope("SPMicrofeedFeedCacheService.GetMiniUserProfile( " + ((profileIdentifier == null) ? "" : profileIdentifier) + " )"))
		{
			List<string> list = new List<string>();
			list.Add(profileIdentifier);
			List<Microsoft.Office.Server.UserProfiles.Cache.UserData> miniUserProfiles = GetMiniUserProfiles(list, partitionID, lookupBy);
			if (miniUserProfiles.Count > 0)
			{
				return miniUserProfiles[0];
			}
			ULS.SendTraceTag(1646934u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "GetMiniUserProfile: User not found in DBCache");
			throw new MicrofeedException(SPMicrofeedStatusCode.ServerErrorUnableToFetchUserProfile);
		}
	}

	internal static List<Microsoft.Office.Server.UserProfiles.Cache.UserData> GetMiniUserProfiles(List<string> accountList, Guid partitionId, MicrofeedLookupUserProfile lookupBy = MicrofeedLookupUserProfile.ByAccountName)
	{
		if (accountList == null || accountList.Count <= 0)
		{
			throw new ArgumentNullException("accountList");
		}
		using (new SPMonitoredScope("SPMicrofeedFeedCacheService.GetMiniUserProfiles( " + accountList.Count + " )"))
		{
			switch (lookupBy)
			{
			case MicrofeedLookupUserProfile.ByAccountName:
				return GetMiniUserProfiles("NTName", partitionId, accountList);
			case MicrofeedLookupUserProfile.ByEmail:
				return GetMiniUserProfiles("Email", partitionId, accountList);
			case MicrofeedLookupUserProfile.BySid:
			{
				List<byte[]> list = new List<byte[]>();
				foreach (string account in accountList)
				{
					SecurityIdentifier securityIdentifier = new SecurityIdentifier(account);
					byte[] array = new byte[securityIdentifier.BinaryLength];
					securityIdentifier.GetBinaryForm(array, 0);
					list.Add(array);
				}
				return GetMiniUserProfiles("SID", partitionId, list);
			}
			default:
				throw new InvalidOperationException();
			}
		}
	}

	internal static List<Microsoft.Office.Server.UserProfiles.Cache.UserData> GetMiniUserProfiles(List<Microsoft.Office.Server.UserProfiles.ColleagueData> accountList, Guid partitionId)
	{
		if (accountList == null || accountList.Count <= 0)
		{
			throw new ArgumentNullException("accountList");
		}
		List<long> list = new List<long>();
		foreach (Microsoft.Office.Server.UserProfiles.ColleagueData account in accountList)
		{
			list.Add(account.RecordID);
		}
		return GetMiniUserProfiles(list, partitionId);
	}

	internal static List<Microsoft.Office.Server.UserProfiles.Cache.UserData> GetMiniUserProfiles(List<long> accountList, Guid partitionId)
	{
		using (new SPMonitoredScope("SPMicrofeedFeedCacheService.GetMiniUserProfiles( " + accountList.Count + " )"))
		{
			return GetMiniUserProfiles("RecordID", partitionId, accountList);
		}
	}

	private static List<Microsoft.Office.Server.UserProfiles.Cache.UserData> GetMiniUserProfiles(string searchColumn, Guid partitionID, IList searchList)
	{
		if (searchList == null || searchList.Count <= 0)
		{
			throw new ArgumentNullException("searchList");
		}
		using Microsoft.Office.Server.UserProfiles.Cache.UserSearchCriteria userSearchCriteria = new Microsoft.Office.Server.UserProfiles.Cache.UserSearchCriteria(searchColumn, partitionID, Guid.Empty, searchList);
		Microsoft.Office.Server.UserProfiles.Cache.IDBCache dBCache = Microsoft.Office.Server.UserProfiles.Cache.DBCache.GetDBCache("UserProfile_Full");
		if (dBCache == null)
		{
			ULS.SendTraceTag(1646935u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "GetMiniUserProfiles: User DB Cache Not Found");
			return new List<Microsoft.Office.Server.UserProfiles.Cache.UserData>();
		}
		List<Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem> list = ((dBCache is Microsoft.Office.Server.UserProfiles.Cache.UserProfileDBCache userProfileDBCache) ? userProfileDBCache.GetBulk(userSearchCriteria, userSearchCriteria.SearchList, respectUserNotFoundCache: true) : dBCache.GetBulk(userSearchCriteria, userSearchCriteria.SearchList));
		return list.ConvertAll((Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem i) => i as Microsoft.Office.Server.UserProfiles.Cache.UserData);
	}

	private static Microsoft.Office.Server.FeedCache.FeedCacheEntity GetFeedCacheEntity(string mbEntityCacheIdentifier, string mySiteUri = null)
	{
		MicroBlogEntityType EntityType = MicroBlogEntityType.None;
		Guid SiteID = Guid.Empty;
		Guid WebID = Guid.Empty;
		Guid PartitionID = Guid.Empty;
		Guid UniqueID = Guid.Empty;
		if (MBUtilities.EntityGuidsFromIdentifier(mbEntityCacheIdentifier, ref EntityType, ref SiteID, ref WebID, ref UniqueID, ref PartitionID))
		{
			return new Microsoft.Office.Server.FeedCache.FeedCacheEntity((Microsoft.Office.Server.FeedCache.FeedCacheEntityType)EntityType, SiteID, WebID, UniqueID, UniqueID, (mySiteUri != null) ? mySiteUri : string.Empty, PartitionID);
		}
		return null;
	}

	private static Microsoft.Office.Server.FeedCache.FeedCacheEntity GetFeedCacheIdentifierEntity(string cacheIdentifier, Microsoft.Office.Server.FeedCache.FeedCacheEntityType eType = Microsoft.Office.Server.FeedCache.FeedCacheEntityType.User)
	{
		Guid result = Guid.Empty;
		Guid result2 = Guid.Empty;
		Guid result3 = Guid.Empty;
		Guid result4 = Guid.Empty;
		int num = 0;
		string[] array = cacheIdentifier.Split('-');
		if (!Guid.TryParse(array[num], out result))
		{
			return null;
		}
		checked
		{
			num++;
			if ((eType & Microsoft.Office.Server.FeedCache.FeedCacheEntityType.UseUniqueID) != Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Unknown)
			{
				if (!Guid.TryParse(array[num], out result2))
				{
					return null;
				}
				num++;
			}
			if (array.Length > num)
			{
				if (!Guid.TryParse(array[num], out result3))
				{
					return null;
				}
				num++;
			}
			if (array.Length > num)
			{
				if (!Guid.TryParse(array[num], out result4))
				{
					return null;
				}
				num++;
			}
			return new Microsoft.Office.Server.FeedCache.FeedCacheEntity(eType, result4, result3, result2, result2, null, result);
		}
	}

	internal static Microsoft.Office.Server.FeedCache.FeedCacheEntity GetFeedCacheEntity(Microsoft.Office.Server.UserProfiles.Cache.UserData miniUserProfile, List<string> socialGraph = null)
	{
		if (miniUserProfile != null)
		{
			socialGraph?.Add(MBUtilities.CreateSocialGraphCacheIdentifier(miniUserProfile));
			return GetFeedCacheEntity(miniUserProfile.FeedIdentifier);
		}
		ULS.SendTraceTag(1923100u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedFeedCacheService.GetFeedCacheEntity( miniUserProfile  ) - user profile unavailable.");
		return null;
	}

	private static Microsoft.Office.Server.FeedCache.FeedCacheEntity GetFeedCacheEntity(UserProfile fullUserProfile, List<string> socialGraph = null)
	{
		if (fullUserProfile != null)
		{
			socialGraph?.Add(MBUtilities.CreateSocialGraphCacheIdentifier(fullUserProfile));
			return GetFeedCacheEntity(fullUserProfile.FeedIdentifier);
		}
		ULS.SendTraceTag(1923101u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedFeedCacheService.GetFeedCacheEntity( fullUserProfile  ) - user profile unavailable.");
		return null;
	}

	private static Microsoft.Office.Server.FeedCache.FeedCacheEntity GetFeedCacheEntity(string feedIdentifier)
	{
		string siteUrl = null;
		string entityIdentifier = null;
		if (MBUtilities.FeedIdentifier(feedIdentifier, ref siteUrl, ref entityIdentifier))
		{
			Microsoft.Office.Server.FeedCache.FeedCacheEntity feedCacheEntity = GetFeedCacheEntity(entityIdentifier, siteUrl);
			if (feedCacheEntity != null)
			{
				return feedCacheEntity;
			}
		}
		ULS.SendTraceTag(1646937u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedFeedCacheService.GetFeedCacheEntity( ) - invalid identifier [{0}]", (entityIdentifier != null) ? entityIdentifier : string.Empty);
		return null;
	}

	private static Microsoft.Office.Server.FeedCache.FeedCacheEntity GetFeedCacheEntity(UserProfile fullUserProfile, Guid termId, List<string> socialGraph)
	{
		Microsoft.Office.Server.FeedCache.FeedCacheEntity feedCacheEntity = new Microsoft.Office.Server.FeedCache.FeedCacheEntity(Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Tag, Guid.Empty, Guid.Empty, Guid.Empty, termId, fullUserProfile.ProfileManager.MySiteHostUrl, fullUserProfile.PartitionID);
		if (feedCacheEntity != null)
		{
			socialGraph.Add(MBUtilities.CreateSocialGraphCacheIdentifier(feedCacheEntity));
			return feedCacheEntity;
		}
		return null;
	}

	private static List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> GetColleagues(UserProfile fullUserProfile, Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults feed, int nMax = 500)
	{
		using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("SPMicrofeedFeedCacheService.GetColleagues");
		List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> list = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntity>();
		int num = 0;
		int count = 0;
		if (fullUserProfile.ColleagueData != null && fullUserProfile.ColleagueData.Count > 0)
		{
			count = fullUserProfile.ColleagueData.Count;
			feed.followedColleagues = GetMiniUserProfiles(fullUserProfile.ColleagueData, fullUserProfile.PartitionID);
			foreach (Microsoft.Office.Server.UserProfiles.Cache.UserData followedColleague in feed.followedColleagues)
			{
				if (string.IsNullOrEmpty(followedColleague.FeedIdentifier))
				{
					continue;
				}
				if (num == nMax)
				{
					break;
				}
				if (followedColleague != null)
				{
					Microsoft.Office.Server.FeedCache.FeedCacheEntity feedCacheEntity = GetFeedCacheEntity(followedColleague, feed.SocialGraph);
					if (feedCacheEntity != null)
					{
						list.Add(feedCacheEntity);
						num = checked(num + 1);
					}
				}
			}
		}
		feed.FollowedCounts.Add(new Microsoft.Office.Server.FeedCache.FeedCacheEntityTypeCountPair(Microsoft.Office.Server.FeedCache.FeedCacheEntityType.User, count));
		object name = sPMonitoredScope.Name;
		sPMonitoredScope.Name = string.Concat(name, " returns ", num, " colleagues ");
		return list;
	}

	private static List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> GetTags(UserProfile fullUserProfile, Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults feed, int nMax = 500)
	{
		using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("SPMicrofeedFeedCacheService.GetTags");
		List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> list = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntity>();
		feed.FollowedTags = fullUserProfile["SPS-HashTags"].GetTaxonomyTermIds();
		feed.FollowedCounts.Add(new Microsoft.Office.Server.FeedCache.FeedCacheEntityTypeCountPair(Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Tag, feed.FollowedTags.Count));
		int num = 0;
		foreach (Guid? followedTag in feed.FollowedTags)
		{
			Guid value = followedTag.Value;
			if (num != nMax)
			{
				Microsoft.Office.Server.FeedCache.FeedCacheEntity feedCacheEntity = GetFeedCacheEntity(fullUserProfile, value, feed.SocialGraph);
				if (feedCacheEntity != null)
				{
					list.Add(feedCacheEntity);
					num = checked(num + 1);
				}
				continue;
			}
			break;
		}
		object name = sPMonitoredScope.Name;
		sPMonitoredScope.Name = string.Concat(name, " returns ", num, " tags. ");
		return list;
	}

	internal static List<Microsoft.Office.Server.UserProfiles.Cache.UserData> GetMiniUserProfilesForRepopulationBulkAddEntry(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, IEnumerable<Microsoft.Office.Server.FeedCache.FeedCacheEntry> entries)
	{
		List<string> list = new List<string>();
		foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntry entry in entries)
		{
			string refEntityId = entry.RefEntityId;
			if (!string.IsNullOrWhiteSpace(refEntityId) && !string.IsNullOrWhiteSpace(entry.RefEntryId) && entry.RefEntityType == 1 && !MBUtilities.IsDottedGuidIdentifier(refEntityId))
			{
				list.Add(refEntityId);
			}
		}
		if (list.Count > 0)
		{
			List<string> list2 = new List<string>();
			foreach (string item in list.Distinct())
			{
				list2.Add(item);
			}
			return GetMiniUserProfiles(list2, entity.PartitionID);
		}
		return new List<Microsoft.Office.Server.UserProfiles.Cache.UserData>();
	}

	internal static bool ValidateRefEntryForRepopulation(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, Microsoft.Office.Server.FeedCache.FeedCacheEntry entry, List<Microsoft.Office.Server.UserProfiles.Cache.UserData> retrievedUserData)
	{
		string refEntity = entry.RefEntityId;
		if (!string.IsNullOrWhiteSpace(refEntity) && !string.IsNullOrWhiteSpace(entry.RefEntryId) && !MBUtilities.IsDottedGuidIdentifier(refEntity))
		{
			Microsoft.Office.Server.UserProfiles.Cache.UserData userData = retrievedUserData.FirstOrDefault((Microsoft.Office.Server.UserProfiles.Cache.UserData userData2) => userData2 != null && userData2.NTName == refEntity);
			if (userData != null)
			{
				Microsoft.Office.Server.FeedCache.FeedCacheEntity feedCacheEntity = GetFeedCacheEntity(userData);
				if (feedCacheEntity != null)
				{
					entry.RefEntityId = feedCacheEntity.CacheIdentifier;
					entry.RefEntityType = (int)feedCacheEntity.EntityType;
					return true;
				}
			}
			ULS.SendTraceTag(1671749u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedFeedCacheService.ValidateRefEntryForRepopulation() entity {0} unable to resolve reference to {1}", entity.CacheIdentifier, refEntity);
			return false;
		}
		return true;
	}

	private static bool ShouldLoadMiniProfile(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcRetEntity)
	{
		return fcRetEntity.DoNotResolveColleagues;
	}

	private Microsoft.Office.Server.UserProfiles.Cache.UserData GetMiniUserProfile(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcRetEntity)
	{
		Microsoft.Office.Server.UserProfiles.Cache.UserData userData = null;
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(UPA);
		if (proxy == null)
		{
			ULS.SendTraceTag(2377421u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedFeedCacheService.GetUserProfile() - UserProfileApplicationProxy not available");
			return null;
		}
		ShouldLoadMiniProfile(fcRetEntity);
		switch (fcRetEntity.LookupBy)
		{
		case MicrofeedLookupUserProfile.ByAccountName:
			userData = GetMiniUserProfile(fcRetEntity.EntityId, fcRetEntity.PartitionID, fcRetEntity.LookupBy);
			break;
		case MicrofeedLookupUserProfile.ByEmail:
			userData = GetMiniUserProfile(fcRetEntity.EntityId, fcRetEntity.PartitionID, fcRetEntity.LookupBy);
			if (userData == null)
			{
				userData = GetMiniUserProfile(fcRetEntity.EntityId, fcRetEntity.PartitionID);
			}
			break;
		}
		if (userData == null)
		{
			ULS.SendTraceTag(2377423u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedFeedCacheService.GetUserProfile() - unable to load profile for user {0}", fcRetEntity.EntityId);
		}
		return userData;
	}

	private UserProfile GetUserProfile(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcRetEntity)
	{
		UserProfile userProfile = null;
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(UPA);
		if (proxy == null)
		{
			ULS.SendTraceTag(1923102u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedFeedCacheService.GetUserProfile() - UserProfileApplicationProxy not available");
			return null;
		}
		ShouldLoadMiniProfile(fcRetEntity);
		UserProfileManager userProfileManager = new UserProfileManager(proxy, fcRetEntity.PartitionID, IgnoreUserPrivacy: true, isWithinProfileSync: false, assumeProfileAdmin: true);
		switch (fcRetEntity.LookupBy)
		{
		case MicrofeedLookupUserProfile.ByAccountName:
			userProfile = userProfileManager.GetUserProfile(fcRetEntity.EntityId, doNotResolveToMasterAccount: false, loadFullProfile: true, loadColleagueRecordIds: true);
			break;
		case MicrofeedLookupUserProfile.ByEmail:
			userProfile = userProfileManager.GetUserProfileByEmail(fcRetEntity.EntityId, doNotResolveToMasterAccount: false, loadFullProfile: true);
			break;
		}
		if (userProfile == null)
		{
			ULS.SendTraceTag(1923103u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedFeedCacheService.GetUserProfile() - unable to load profile for user {0}", fcRetEntity.EntityId);
		}
		return userProfile;
	}

	private static void PopulateSocialGraph(UserProfile fullUserProfile, Microsoft.Office.Server.FeedCache.FeedCacheEntity entity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities, Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults feed)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("SPMicrofeedFeedCacheService.PopulateSocialGraph", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_PopulateSocialGraph_Duration))
		{
			if (entity != null && followedEntities != null)
			{
				if (followedEntities.FirstOrDefault((Microsoft.Office.Server.FeedCache.FeedCacheEntity entry) => entry.CacheIdentifier == entity.CacheIdentifier) == null)
				{
					followedEntities.Add(entity);
				}
				if (fullUserProfile != null)
				{
					feed.SocialGraph.Add(MBUtilities.CreateSocialGraphCacheIdentifier(entity, fullUserProfile.ID));
					followedEntities.AddRange(GetColleagues(fullUserProfile, feed));
					followedEntities.AddRange(GetTags(fullUserProfile, feed));
				}
			}
		}
	}

	private bool GetAndValidateRetrievalEntityProfile(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcRetEntity, out UserProfile entityProfile)
	{
		if (!GetRetrievalEntityProfile(fcRetEntity, out entityProfile) || entityProfile == null || fcRetEntity.Entity == null)
		{
			ULS.SendTraceTag(2377425u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "GetAndValidateRetrievalEntityProfile: validation failed");
			return false;
		}
		ULS.SendTraceTag(2377426u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "GetAndValidateRetrievalEntityProfile: validation succeeded");
		return true;
	}

	private bool GetRetrievalEntityProfile(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcRetEntity, out UserProfile entityProfile)
	{
		bool hasSocialCapabilities;
		return GetRetrievalEntityProfile(fcRetEntity, out entityProfile, out hasSocialCapabilities);
	}

	private bool GetRetrievalEntityProfile(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcRetEntity, out UserProfile entityProfile, out bool hasSocialCapabilities)
	{
		bool flag = false;
		entityProfile = null;
		hasSocialCapabilities = false;
		if (fcRetEntity != null)
		{
			if (ShouldLoadMiniProfile(fcRetEntity))
			{
				Microsoft.Office.Server.UserProfiles.Cache.UserData miniUserProfile = GetMiniUserProfile(fcRetEntity);
				if (miniUserProfile != null)
				{
					fcRetEntity.Entity = GetFeedCacheEntity(miniUserProfile);
					if (fcRetEntity.Entity != null)
					{
						hasSocialCapabilities = ((PersonalSiteCapabilities)miniUserProfile.PersonalSiteCapabilities).HasFlag(PersonalSiteCapabilities.Social);
						flag = true;
					}
					else
					{
						miniUserProfile = null;
					}
				}
			}
			else
			{
				entityProfile = GetUserProfile(fcRetEntity);
				if (entityProfile != null)
				{
					fcRetEntity.Entity = GetFeedCacheEntity(entityProfile);
					if (fcRetEntity.Entity != null)
					{
						hasSocialCapabilities = entityProfile.PersonalSiteCapabilities.HasFlag(PersonalSiteCapabilities.Social);
						flag = true;
					}
					else
					{
						entityProfile = null;
					}
				}
			}
		}
		ULS.SendTraceTag(2377427u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "GetRetrievalEntityProfile: returning {0}", flag);
		return flag;
	}

	internal Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults GetCategoricalFeed(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcRetEntity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("SPMicrofeedFeedCacheService.GetCategoricalFeed", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_Duration))
		{
			Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults feedCacheConsolidatedResults = new Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults();
			UserProfile entityProfile = null;
			if (!GetAndValidateRetrievalEntityProfile(fcRetEntity, out entityProfile))
			{
				feedCacheConsolidatedResults.Incomplete = true;
			}
			else
			{
				Microsoft.Office.Server.FeedCache.FeedCacheEntity entity = fcRetEntity.Entity;
				RefreshFollowedContentIfNeeded(entity, followedEntities);
				PopulateSocialGraph(entityProfile, entity, followedEntities, feedCacheConsolidatedResults);
				feedCacheConsolidatedResults.ConsolidatedFeed = FeedCache.GetCategoricalFeed(entity, followedEntities, fcRetOptions.NewerThan, fcRetOptions.OlderThan, fcRetOptions.Timeout);
				ProcessFeed(feedCacheConsolidatedResults, fcRetOptions, followedEntities, entity.PartitionID);
			}
			if (feedCacheConsolidatedResults.Incomplete)
			{
				feedCacheConsolidatedResults.ConsolidatedFeed.SetResultIncomplete();
			}
			return feedCacheConsolidatedResults;
		}
	}

	internal Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults GetPublishedFeed(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcTargetEntity, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcViewingEntity, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("SPMicrofeedFeedCacheService.GetPublishedFeed", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_Duration))
		{
			Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults feedCacheConsolidatedResults = new Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults();
			List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntity>();
			bool flag = false;
			bool hasSocialCapabilities = false;
			if (fcTargetEntity == null)
			{
				return feedCacheConsolidatedResults;
			}
			Microsoft.Office.Server.FeedCache.FeedCacheEntity entity = fcTargetEntity.Entity;
			if (entity == null)
			{
				UserProfile entityProfile = null;
				flag = GetRetrievalEntityProfile(fcTargetEntity, out entityProfile, out hasSocialCapabilities);
				if (flag)
				{
					entity = fcTargetEntity.Entity;
				}
			}
			Microsoft.Office.Server.FeedCache.FeedCacheEntity feedCacheEntity = null;
			UserProfile entityProfile2 = null;
			if (fcViewingEntity == null)
			{
				feedCacheEntity = entity;
				if (feedCacheEntity != null && feedCacheEntity.EntityType == Microsoft.Office.Server.FeedCache.FeedCacheEntityType.User && !flag)
				{
					GetRetrievalEntityProfile(fcTargetEntity, out entityProfile2, out hasSocialCapabilities);
				}
			}
			else
			{
				feedCacheEntity = fcViewingEntity.Entity;
				if (feedCacheEntity == null && GetRetrievalEntityProfile(fcViewingEntity, out entityProfile2, out hasSocialCapabilities))
				{
					feedCacheEntity = fcViewingEntity.Entity;
				}
			}
			if (feedCacheEntity != null && feedCacheEntity.EntityType != Microsoft.Office.Server.FeedCache.FeedCacheEntityType.User)
			{
				hasSocialCapabilities = true;
			}
			if (entity == null || feedCacheEntity == null)
			{
				feedCacheConsolidatedResults.Incomplete = true;
			}
			else if (hasSocialCapabilities && FeedCache != null && fcRetOptions != null)
			{
				PopulateSocialGraph(entityProfile2, feedCacheEntity, followedEntities, feedCacheConsolidatedResults);
				feedCacheConsolidatedResults.ConsolidatedFeed = FeedCache.GetPublishedFeed(feedCacheEntity, entity, fcRetOptions.MaxTotalItems, fcRetOptions.NewerThan, fcRetOptions.OlderThan);
				List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> list = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntity>();
				list.Add(entity);
				ProcessFeed(feedCacheConsolidatedResults, fcRetOptions, list, entity.PartitionID);
			}
			if (feedCacheConsolidatedResults.Incomplete && feedCacheConsolidatedResults.ConsolidatedFeed != null)
			{
				feedCacheConsolidatedResults.ConsolidatedFeed.SetResultIncomplete();
			}
			return feedCacheConsolidatedResults;
		}
	}

	internal Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults GetConsolidatedFeed(Microsoft.Office.Server.FeedCache.FeedCacheRetrievalEntity fcRetEntity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions)
	{
		using (new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("SPMicrofeedFeedCacheService.GetConsolidatedFeed", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_Duration))
		{
			Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults feedCacheConsolidatedResults = new Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults();
			UserProfile entityProfile = null;
			if (!GetAndValidateRetrievalEntityProfile(fcRetEntity, out entityProfile))
			{
				feedCacheConsolidatedResults.Incomplete = true;
			}
			else
			{
				Microsoft.Office.Server.FeedCache.FeedCacheEntity entity = fcRetEntity.Entity;
				RefreshFollowedContentIfNeeded(entity, followedEntities);
				PopulateSocialGraph(entityProfile, entity, followedEntities, feedCacheConsolidatedResults);
				feedCacheConsolidatedResults.ConsolidatedFeed = FeedCache.GetConsolidatedFeed(entity, followedEntities, fcRetOptions.MaxItemsPerEntity, fcRetOptions.MaxNumberEntities, fcRetOptions.MaxTotalItems, fcRetOptions.Timeout, fcRetOptions.NewerThan, fcRetOptions.OlderThan);
				ProcessFeed(feedCacheConsolidatedResults, fcRetOptions, followedEntities, entity.PartitionID);
			}
			if (feedCacheConsolidatedResults.Incomplete)
			{
				feedCacheConsolidatedResults.ConsolidatedFeed.SetResultIncomplete();
			}
			return feedCacheConsolidatedResults;
		}
	}

	private void ProcessFeed(Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults feed, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities, Guid tenantPartition)
	{
		checked
		{
			using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("SPMicrofeedFeedCacheService.ProcessFeed", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_ProcessFeed_Duration);
			ProcessReferencePosts(feed.ConsolidatedFeed, fcRetOptions, followedEntities);
			sPMicroblogUsageMonitoredScope.TelemetryEntry.MicroblogService_FollowedEntity_Count += followedEntities.Count;
			int numExcessItems = 0;
			ProcessFeedSizeAndParticipants(feed, fcRetOptions, tenantPartition, ref numExcessItems);
			PrepareMinimalResultSet(feed.ConsolidatedFeed);
			sPMicroblogUsageMonitoredScope.TelemetryEntry.MicroblogService_ConsolidatedFeed_Count += feed.ConsolidatedFeed.Count;
			sPMicroblogUsageMonitoredScope.TelemetryEntry.MicroblogService_FeedParticipant_Count += feed.Participants.Count;
		}
	}

	private void ProcessReferencePosts(Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection feed, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities)
	{
		checked
		{
			using Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope sPMicroblogUsageMonitoredScope = new Microsoft.Office.Server.Microfeed.SPMicroblogUsageMonitoredScope("SPMicrofeedFeedCacheService.ProcessReferencePosts", Microsoft.Office.Server.Microfeed.SPMicroblogUsageField.MicroblogService_ProcessReferencePosts_Duration);
			int num = 0;
			if (feed != null && feed.Count > 0)
			{
				List<Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection> referenceThreadList = GetReferenceThreadList(feed, followedEntities);
				if (referenceThreadList != null && referenceThreadList.Count > 0 && (fcRetOptions.IncludedTypes & 0x1B8) != 0)
				{
					sPMicroblogUsageMonitoredScope.TelemetryEntry.MicroblogService_ReferenceThread_Count += referenceThreadList.Count;
					Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection entries = FeedCache.GetEntries(referenceThreadList);
					if (entries != null && entries.Count > 0)
					{
						num = MergeReferencedThreads(feed, entries);
					}
				}
			}
			object name = sPMicroblogUsageMonitoredScope.Name;
			sPMicroblogUsageMonitoredScope.Name = string.Concat(name, " resolved ", num, " refs");
		}
	}

	private static void PrepareMinimalResultSet(Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection feed)
	{
		using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("SPMicrofeedFeedCacheService.PrepareMinimalResultSet");
		int num = feed.RemoveInvalidatedEntries();
		object name = sPMonitoredScope.Name;
		sPMonitoredScope.Name = string.Concat(name, " removed ", num, " entries");
	}

	private static void ProcessFeedSizeAndParticipants(Microsoft.Office.Server.Microfeed.FeedCacheConsolidatedResults feed, Microsoft.Office.Server.FeedCache.FeedCacheRetrievalOptions fcRetOptions, Guid tenantPartition, ref int numExcessItems)
	{
		checked
		{
			using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("SPMicrofeedFeedCacheService.ProcessFeedSizeAndParticipants ");
			Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList sPMicrofeedParticipantList = new Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList();
			bool flag = false;
			if (fcRetOptions.DefinitionIds != null && fcRetOptions.DefinitionIds.Count() > 0)
			{
				flag = true;
			}
			bool flag2 = (fcRetOptions.IncludedTypes & 4) == 0;
			int num = 0;
			int maxTotalItems = fcRetOptions.MaxTotalItems;
			foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntry item in feed.ConsolidatedFeed)
			{
				if (item.EntryIsInvalidForClient())
				{
					continue;
				}
				if (item.EntryIsPromotableReference())
				{
					item.MarkEntryAsInvalidForClient();
					continue;
				}
				if (flag && !fcRetOptions.DefinitionIds.Contains(item.MicroBlogDefinitionId))
				{
					item.MarkEntryAsInvalidForClient();
					continue;
				}
				if (fcRetOptions.IncludedTypes != 0)
				{
					if ((fcRetOptions.IncludedTypes & item.MicroBlogType) == 0)
					{
						item.MarkEntryAsInvalidForClient();
						continue;
					}
					if (flag2 && !item.EntryIsReference())
					{
						string entrySecondaryData = (item.EntrySecondaryData2 = null);
						item.EntrySecondaryData1 = entrySecondaryData;
					}
				}
				if (fcRetOptions.DropTrimmablePosts && item.SecurityTrim != 0)
				{
					item.MarkEntryAsInvalidForClient();
				}
				else if (maxTotalItems > 0 && num < maxTotalItems)
				{
					if (item.SecurityTrim == 0)
					{
						num++;
					}
					feed.TrackTimeRange(item.EntryModifiedUtcTime);
					sPMicrofeedParticipantList.Add(new Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList(item.Participants));
				}
				else
				{
					numExcessItems++;
					item.MarkEntryAsInvalidForClient();
				}
			}
			if (sPMicrofeedParticipantList.Count > 0)
			{
				List<string> list = new List<string>();
				for (int i = 0; i < sPMicrofeedParticipantList.Count; i++)
				{
					string participantName = sPMicrofeedParticipantList[i];
					if (!string.IsNullOrWhiteSpace(participantName) && !MBUtilities.IsDottedGuidIdentifier(participantName))
					{
						Microsoft.Office.Server.UserProfiles.Cache.UserData userData = feed.followedColleagues.FirstOrDefault((Microsoft.Office.Server.UserProfiles.Cache.UserData item) => item.NTName == participantName);
						if (userData != null)
						{
							feed.Participants.Add(userData);
						}
						else
						{
							list.Add(participantName);
						}
					}
				}
				if (list.Count > 0)
				{
					feed.Participants.AddRange(GetMiniUserProfiles(list, tenantPartition));
				}
			}
			sPMonitoredScope.Name = sPMonitoredScope.Name + feed.Participants.Count + " feed participants";
		}
	}

	private static List<Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection> GetReferenceThreadList(Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection feed, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities)
	{
		using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("SPMicrofeedFeedCacheService.GetReferenceThreadList");
		List<Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection> list = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection>();
		List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> list2 = new List<Microsoft.Office.Server.FeedCache.FeedCacheEntity>();
		List<Microsoft.Office.Server.FeedCache.FeedCacheEntry> allReferencePosts = feed.GetAllReferencePosts();
		if (allReferencePosts.Count > 0)
		{
			foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntry item in allReferencePosts)
			{
				bool flag = false;
				Microsoft.Office.Server.FeedCache.FeedCacheEntity ownerEntity = GetFeedCacheIdentifierEntity(item.RefEntityId, (Microsoft.Office.Server.FeedCache.FeedCacheEntityType)item.RefEntityType);
				if (ownerEntity == null)
				{
					flag = true;
				}
				else
				{
					Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection feedCacheEntryIdentifierCollection = list.Find((Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection item) => item.Entity.CacheIdentifier == ownerEntity.CacheIdentifier);
					if (feedCacheEntryIdentifierCollection == null)
					{
						if (list2.Contains(ownerEntity))
						{
							flag = true;
						}
						else if (followedEntities.FirstOrDefault((Microsoft.Office.Server.FeedCache.FeedCacheEntity item) => item.CacheIdentifier == ownerEntity.CacheIdentifier) != null)
						{
							list2.Add(ownerEntity);
							flag = true;
						}
						else
						{
							feedCacheEntryIdentifierCollection = new Microsoft.Office.Server.FeedCache.FeedCacheEntryIdentifierCollection(ownerEntity);
							if (feedCacheEntryIdentifierCollection != null)
							{
								list.Add(feedCacheEntryIdentifierCollection);
							}
						}
					}
					if (feedCacheEntryIdentifierCollection == null)
					{
						flag = true;
					}
					else if (feedCacheEntryIdentifierCollection.EntryIdentifiers.Contains(item.RefEntryId))
					{
						flag = true;
					}
					else
					{
						feedCacheEntryIdentifierCollection.EntryIdentifiers.Add(item.RefEntryId);
						feed.MarkReferringEntryAsRefLookupPending(item.RefEntryId);
					}
				}
				if (flag)
				{
					feed.MarkReferringEntryForDedupe(item.RefEntryId);
				}
			}
			object name = sPMonitoredScope.Name;
			sPMonitoredScope.Name = string.Concat(name, " found ", allReferencePosts.Count, " ref posts to ", list.Count, " entities");
		}
		return list;
	}

	private static int MergeReferencedThreads(Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection feed, Microsoft.Office.Server.FeedCache.FeedCacheEntryCollection refThreads)
	{
		using (new SPMonitoredScope("SPMicrofeedFeedCacheService.MergeReferencedThreads"))
		{
			int num = 0;
			if (feed != null && refThreads != null && refThreads.Count > 0)
			{
				foreach (Microsoft.Office.Server.FeedCache.FeedCacheEntry refThread in refThreads)
				{
					Microsoft.Office.Server.FeedCache.FeedCacheEntry feedCacheEntry = feed.FindReferringEntry(refThread.EntryIdentifier);
					if (feedCacheEntry != null)
					{
						if (feedCacheEntry.EntryIsPromotableReference())
						{
							feedCacheEntry.EntryData = refThread.EntryData;
							feedCacheEntry.EntrySecondaryData1 = refThread.EntrySecondaryData1;
							feedCacheEntry.EntrySecondaryData2 = refThread.EntrySecondaryData2;
							feedCacheEntry.MicroBlogType = refThread.MicroBlogType;
							feedCacheEntry.MicroBlogDefinitionId = refThread.MicroBlogDefinitionId;
							ULS.SendTraceTag(1923104u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedFeedCacheService.MergeReferencedThreads() - promoted entity {0} entry {1} ref to {2} {3}.", feedCacheEntry.CacheRegionEntity.CacheIdentifier, feedCacheEntry.EntryIdentifier, refThread.CacheRegionEntity.CacheIdentifier, refThread.EntryIdentifier);
						}
						else
						{
							feedCacheEntry.EntrySecondaryData1 = refThread.EntryData;
							feedCacheEntry.EntrySecondaryData2 = refThread.EntrySecondaryData1;
							feedCacheEntry.EntrySecondaryData3 = refThread.EntrySecondaryData2;
							ULS.SendTraceTag(1923105u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedFeedCacheService.MergeReferencedThreads() - resolved entity {0} entry {1} ref to {2} {3}.", feedCacheEntry.CacheRegionEntity.CacheIdentifier, feedCacheEntry.EntryIdentifier, refThread.CacheRegionEntity.CacheIdentifier, refThread.EntryIdentifier);
						}
						Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList sPMicrofeedParticipantList = new Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList(feedCacheEntry.Participants);
						Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList fpl = new Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList(refThread.Participants);
						sPMicrofeedParticipantList.Add(fpl);
						feedCacheEntry.Participants = sPMicrofeedParticipantList.ToString();
						feedCacheEntry.RefEntityId = refThread.CacheRegionEntity.CacheIdentifier;
						feedCacheEntry.RefEntityType = (int)refThread.CacheRegionEntity.EntityType;
						num = checked(num + 1);
					}
					else
					{
						ULS.SendTraceTag(1650706u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedFeedCacheService.ProcessReferencePosts() - unable to locate referring entry for {0} {1}.", refThread.CacheRegionEntity.CacheIdentifier, refThread.EntryIdentifier);
					}
				}
			}
			return num;
		}
	}

	private void RefreshFollowedContentIfNeeded(Microsoft.Office.Server.FeedCache.FeedCacheEntity userEntity, List<Microsoft.Office.Server.FeedCache.FeedCacheEntity> followedEntities)
	{
		if (followedEntities == null || followedEntities.Count <= 0)
		{
			return;
		}
		using (new SPMonitoredScope("SPMicrofeedFeedCacheService.RefreshFollowedContentIfNeeded"))
		{
			try
			{
				Microsoft.Office.Server.FeedCache.FeedCacheEntity entity = new Microsoft.Office.Server.FeedCache.FeedCacheEntity(Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Tag, Guid.Empty, Guid.Empty, Guid.Empty, userEntity.SiteID, null, userEntity.PartitionID);
				if (!FeedCache.IsEntityActivelyFollowed(entity))
				{
					using (new SPMonitoredScope("Sentinel not found, refreshing Followed Content"))
					{
						FeedCache.RefreshFollowedEntities(followedEntities);
						FeedCache.NewEntityFollower(entity);
						return;
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1648458u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedFeedCacheService.RefreshFollowedContentIfNeeded: Exception: {0}", ex.ToString());
			}
		}
	}
}
