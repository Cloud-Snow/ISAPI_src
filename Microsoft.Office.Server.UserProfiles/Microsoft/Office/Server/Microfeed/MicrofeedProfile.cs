using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.UserProfiles.Cache;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

internal sealed class MicrofeedProfile
{
	private MicroBlogEntity m_mbEntity;

	private Microsoft.Office.Server.UserProfiles.MicroBlogInfo m_mbInfo;

	private List<string> m_followedColleaguesAcIds;

	private List<string> m_followedColleaguesNames;

	private int m_nFollowedColleagues;

	private List<string> m_followedContentAcIds;

	private List<string> m_followedSitesWithFeedsAcIds;

	private int m_nFollowedContent;

	private List<string> m_followedTagIds;

	private int m_nFollowedTags;

	private Microsoft.Office.Server.Microfeed.SPMicrofeedSocialProperties m_SocialProperties;

	private bool m_hasAttemptMBInfoLoad;

	internal Microsoft.Office.Server.Microfeed.SPMicrofeedSocialProperties SocialProperties
	{
		get
		{
			if (m_SocialProperties == null && m_mbInfo != null)
			{
				m_SocialProperties = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.SPMicrofeedSocialProperties>.FromDcsString(m_mbInfo.SocialProperties);
			}
			if (m_SocialProperties == null)
			{
				m_SocialProperties = new Microsoft.Office.Server.Microfeed.SPMicrofeedSocialProperties();
			}
			return m_SocialProperties;
		}
	}

	internal MicrofeedProfile(MicroBlogEntity mbpEntity)
	{
		Initialize(mbpEntity);
	}

	public void Initialize(MicroBlogEntity mbpEntity)
	{
		m_mbEntity = mbpEntity;
	}

	public int GetUnreadMentionsCount()
	{
		EnsureMicroblogInfo();
		if (m_mbInfo != null)
		{
			return m_mbInfo.UnreadMentions;
		}
		ULS.SendTraceTag(1713490u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicrofeedProfile.GetUnreadMentionsCount unable to load MicroblogInfo");
		return 0;
	}

	public void IncrementUnreadMentionsCount()
	{
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = GetDataStoreInstance(elevate: true);
				int unreadMentions = sPSocialDataStore.IncrementUnreadMentions();
				if (m_mbInfo != null)
				{
					m_mbInfo.UnreadMentions = unreadMentions;
				}
			});
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2380809u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MicrofeedProfile.IncrementUnreadMentionsCount() - {0} : {1}", m_mbEntity.AccountName, ex.ToString());
		}
	}

	public void ResetUnreadMentionsCount()
	{
		try
		{
			using Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = GetDataStoreInstance(elevate: true);
			int unreadMentions = sPSocialDataStore.ResetUnreadMentions();
			if (m_mbInfo != null)
			{
				m_mbInfo.UnreadMentions = unreadMentions;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2380810u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MicrofeedProfile.ResetUnreadMentionsCount() - {0} : {1}", m_mbEntity.AccountName, ex.ToString());
		}
	}

	public string GetLastPostId()
	{
		EnsureMicroblogInfo();
		if (m_mbInfo != null)
		{
			return m_mbInfo.LastPostId;
		}
		return "5E9079CA-7072-4E9D-9846-30FE8743FE6B";
	}

	public void SetLastPostId(string postId)
	{
		EnsureMicroblogInfo();
		if (m_mbInfo != null)
		{
			using (Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = GetDataStoreInstance())
			{
				sPSocialDataStore.SetLastPostId(postId);
			}
		}
	}

	public bool IsLikedPost(string postId)
	{
		try
		{
			EnsureMicroblogInfo();
			if (m_mbInfo != null)
			{
				return SocialProperties.IsLikedPost(postId);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2364429u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MicrofeedProfile.IsLikedPost() - {0} post {1} : {2}", m_mbEntity.AccountName, postId, ex.ToString());
		}
		return false;
	}

	public void SetLikedPost(string postId, Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation liked)
	{
		try
		{
			EnsureMicroblogInfo();
			if (m_mbInfo == null)
			{
				return;
			}
			if (SocialProperties.SetLike(postId, liked))
			{
				using (Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = GetDataStoreInstance())
				{
					ULS.SendTraceTag(2364427u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicrofeedProfile.SetLikedPost() updating SocialDataStore  {0} {1} post {2}", m_mbEntity.AccountName, liked, postId);
					string socialProperties = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.SPMicrofeedSocialProperties>.ToDcsString(SocialProperties);
					sPSocialDataStore.SetSocialProperties(socialProperties);
					return;
				}
			}
			ULS.SendTraceTag(2364428u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicrofeedProfile.SetLikedPost() SocialDataStore update not required {0} {1} post {2}", m_mbEntity.AccountName, liked, postId);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2380811u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MicrofeedProfile.SetLikedPost() - {0} {1} post {2} : {3}", m_mbEntity.AccountName, liked, postId, ex.ToString());
		}
	}

	public List<string> GetAllFollowedEntities(Microsoft.Office.Server.FeedCache.FeedCacheEntityType requestedTypes)
	{
		using (new SPMonitoredScope("MicrofeedProfile.GetAllFollowedEntities()"))
		{
			List<string> list = new List<string>();
			if ((requestedTypes & Microsoft.Office.Server.FeedCache.FeedCacheEntityType.User) != Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Unknown)
			{
				list.AddRange(GetFollowedColleagueEntities());
			}
			if ((requestedTypes & Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Document) != Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Unknown || (requestedTypes & Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Site) != Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Unknown)
			{
				list.AddRange(GetFollowedContentEntities());
			}
			if ((requestedTypes & Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Tag) != Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Unknown)
			{
				list.AddRange(GetFollowedTagEntities());
			}
			return list;
		}
	}

	public void EnsureFollowedEntityInfoLoaded(MicroBlogEntityType eType)
	{
		if (eType.HasFlag(MicroBlogEntityType.User))
		{
			GetNumFollowedColleagueEntities();
		}
		if (eType.HasFlag(MicroBlogEntityType.Tag))
		{
			GetNumFollowedTagEntities();
		}
		if (eType.HasFlag(MicroBlogEntityType.Document) || eType.HasFlag(MicroBlogEntityType.Site))
		{
			GetNumFollowedContentEntities();
		}
	}

	public List<string> GetFollowedSitesWithFeeds()
	{
		if (m_followedSitesWithFeedsAcIds == null)
		{
			GetFollowedContentEntities();
		}
		return m_followedSitesWithFeedsAcIds;
	}

	private List<string> GetFollowedColleagueEntities()
	{
		checked
		{
			using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("GetFollowedColleaguesEntities( " + m_mbEntity.AccountName + " )");
			if (m_followedColleaguesAcIds != null)
			{
				sPMonitoredScope.Name += " from local member";
			}
			else
			{
				m_followedColleaguesAcIds = new List<string>();
				m_followedColleaguesNames = new List<string>();
				if (m_mbEntity.IsSelf)
				{
					int num = 0;
					List<long> list = new List<long>();
					if (m_mbEntity.m_IsFullProfile)
					{
						List<Microsoft.Office.Server.UserProfiles.ColleagueData> colleagueData = m_mbEntity.Profile.ColleagueData;
						if (colleagueData != null && colleagueData.Count > 0)
						{
							foreach (Microsoft.Office.Server.UserProfiles.ColleagueData item in colleagueData)
							{
								if (num != Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxFollowedColleagues)
								{
									list.Add(item.RecordID);
									num++;
									continue;
								}
								break;
							}
						}
					}
					else
					{
						Colleague[] items = m_mbEntity.Profile.Colleagues.GetItems();
						m_nFollowedColleagues = items.Length;
						Colleague[] array = items;
						foreach (Colleague colleague in array)
						{
							if (num == Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxFollowedColleagues)
							{
								break;
							}
							if (colleague.Profile != null)
							{
								list.Add(colleague.Profile.RecordId);
							}
							num++;
						}
					}
					List<Microsoft.Office.Server.UserProfiles.Cache.UserData> userData = MBUtilities.GetUserData(list, null);
					m_nFollowedColleagues = userData.Count;
					foreach (Microsoft.Office.Server.UserProfiles.Cache.UserData item2 in userData)
					{
						if (item2 != null)
						{
							if (num == Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxFollowedColleagues)
							{
								break;
							}
							MicroBlogEntity microBlogEntity = m_mbEntity.UserDictionary.AddFollowedColleague(item2);
							m_followedColleaguesNames.Add(microBlogEntity.AccountName);
							if (microBlogEntity.Status == SPMicrofeedStatusCode.Success)
							{
								m_followedColleaguesAcIds.Add(microBlogEntity.Identifier);
								num++;
							}
						}
					}
				}
			}
			return m_followedColleaguesAcIds;
		}
	}

	private int GetNumFollowedColleagueEntities()
	{
		if (m_followedColleaguesAcIds == null)
		{
			GetFollowedColleagueEntities();
		}
		return m_nFollowedColleagues;
	}

	private List<string> GetFollowedTagEntities()
	{
		using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("GetFollowedTagEntities( " + m_mbEntity.AccountName + " )");
		if (m_followedTagIds != null)
		{
			sPMonitoredScope.Name += " from local member";
		}
		else
		{
			m_followedTagIds = new List<string>();
			if (m_mbEntity.IsSelf)
			{
				List<Guid?> taxonomyTermIds = m_mbEntity.Profile["SPS-HashTags"].GetTaxonomyTermIds();
				int num = 0;
				if (taxonomyTermIds == null)
				{
					m_nFollowedTags = 0;
				}
				else
				{
					m_nFollowedTags = taxonomyTermIds.Count;
					foreach (Guid? item in taxonomyTermIds)
					{
						Guid value = item.Value;
						if (num != Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxFollowedTags)
						{
							num = checked(num + 1);
							MicroBlogEntity microBlogEntity = m_mbEntity.UserDictionary.AddFollowedTag(value, "");
							m_followedTagIds.Add(microBlogEntity.Identifier);
							continue;
						}
						break;
					}
				}
			}
		}
		return m_followedTagIds;
	}

	private int GetNumFollowedTagEntities()
	{
		if (m_followedTagIds == null)
		{
			GetFollowedTagEntities();
		}
		return m_nFollowedTags;
	}

	internal Microsoft.Office.Server.UserProfiles.SPSocialDataStore GetDataStoreInstance(bool elevate = false)
	{
		using Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper sPMicrofeedStoreContextWrapper = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper();
		SPWeb web = sPMicrofeedStoreContextWrapper.Store.WebCache.GetWeb(m_mbEntity.PersonalURI.AbsoluteUri, elevate);
		return new Microsoft.Office.Server.UserProfiles.SPSocialDataStore(web, m_mbEntity.PersonalURI.AbsoluteUri);
	}

	private void EnsureMicroblogInfo()
	{
		using (new SPMonitoredScope("EnsureMicroblogInfo( " + m_mbEntity.AccountName + " )"))
		{
			if (m_hasAttemptMBInfoLoad)
			{
				return;
			}
			m_hasAttemptMBInfoLoad = true;
			if (!m_mbEntity.IsSelf || !m_mbEntity.IsUser(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No))
			{
				return;
			}
			try
			{
				using Microsoft.Office.Server.UserProfiles.SPSocialDataStore sPSocialDataStore = GetDataStoreInstance();
				m_mbInfo = sPSocialDataStore.GetMicroblogConsolidatedInfo();
			}
			catch (Exception ex)
			{
				if (ex is Microsoft.Office.Server.UserProfiles.SocialDataStoreException { ErrorCode: 0 })
				{
					try
					{
						using Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper sPMicrofeedStoreContextWrapper = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper();
						string socialProperties = sPMicrofeedStoreContextWrapper.Store.GetSocialProperties(m_mbEntity.AccountName);
						m_mbInfo = new Microsoft.Office.Server.UserProfiles.MicroBlogInfo();
						if (!string.IsNullOrEmpty(socialProperties))
						{
							m_mbInfo.SocialProperties = socialProperties;
						}
						return;
					}
					catch (Exception ex3)
					{
						ULS.SendTraceTag(2461778u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "MicrofeedProfile.EnsureMicroblogInfo() Failed S2S SocialProperties.get() : {0}", ex3.ToString());
						return;
					}
				}
				ULS.SendTraceTag(2380812u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "MicrofeedProfile.EnsureMicroblogInfo() Failed : {0}", ex.ToString());
			}
		}
	}

	private List<string> GetFollowedContentEntities()
	{
		checked
		{
			using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("GetFollowedContentEntities( " + m_mbEntity.AccountName + " )");
			if (m_followedContentAcIds != null)
			{
				sPMonitoredScope.Name += " from local member";
			}
			else
			{
				EnsureMicroblogInfo();
				m_followedContentAcIds = new List<string>();
				m_followedSitesWithFeedsAcIds = new List<string>();
				int num = 0;
				int num2 = 0;
				if (m_mbInfo != null)
				{
					FollowedItem[] followedItems = m_mbInfo.FollowedItems;
					foreach (FollowedItem followedItem in followedItems)
					{
						if (followedItem.ItemType == FollowedItemType.Document)
						{
							num++;
						}
						else if (followedItem.ItemType == FollowedItemType.Site)
						{
							num2++;
						}
						if (!followedItem.Hidden)
						{
							MicroBlogEntity microBlogEntity = m_mbEntity.UserDictionary.AddFollowedContent(followedItem);
							m_followedContentAcIds.Add(microBlogEntity.Identifier);
							if (followedItem.HasFeed && followedItem.ItemType == FollowedItemType.Site)
							{
								m_followedSitesWithFeedsAcIds.Add(microBlogEntity.Identifier);
							}
						}
					}
				}
				m_nFollowedContent = m_followedContentAcIds.Count;
				Microsoft.Office.Server.UserProfiles.UserProfileGlobal.AddFollowedCountToThreadContext(Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Document, num);
				Microsoft.Office.Server.UserProfiles.UserProfileGlobal.AddFollowedCountToThreadContext(Microsoft.Office.Server.FeedCache.FeedCacheEntityType.Site, num2);
			}
			return m_followedContentAcIds;
		}
	}

	private int GetNumFollowedContentEntities()
	{
		if (m_followedContentAcIds == null)
		{
			GetFollowedContentEntities();
		}
		return m_nFollowedContent;
	}

	public int GetFollowedCount()
	{
		return checked(GetNumFollowedContentEntities() + GetNumFollowedColleagueEntities() + GetNumFollowedTagEntities());
	}
}
