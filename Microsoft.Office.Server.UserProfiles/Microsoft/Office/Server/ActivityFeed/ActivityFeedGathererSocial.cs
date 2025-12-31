using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Infrastructure;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Social;
using Microsoft.Office.Server.SocialData;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.ActivityFeed;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class ActivityFeedGathererSocial
{
	private ActivityManager m_ActivityManager;

	private DateTime m_GathererRunTime;

	internal ActivityFeedGathererSocial(ActivityManager activityManager)
	{
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TagsAndNotesDeprecation))
		{
			StackTrace stackTrace = new StackTrace();
			StackFrame[] frames = stackTrace.GetFrames();
			StringBuilder stringBuilder = new StringBuilder();
			StackFrame[] array = frames;
			foreach (StackFrame stackFrame in array)
			{
				stringBuilder.Append(stackFrame.GetMethod().Name);
				stringBuilder.Append(Environment.NewLine);
			}
			ULS.SendTraceTag(6586754u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ActivityGathererSocial Stack frames: " + stringBuilder.ToString());
		}
		m_ActivityManager = activityManager;
		m_GathererRunTime = DateTime.UtcNow;
	}

	internal void ExecuteActivityFeedJob(DateTime previousRunTime)
	{
		try
		{
			GatherSocialComments(previousRunTime);
			GatherSocialRatings(previousRunTime);
			GatherSocialTags(previousRunTime);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1701851499u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererSocial.ExecuteActivityFeedJob: Data Base Access, Exception: {0} : {1}", m_ActivityManager.PartitionID.ToString(), ex);
		}
	}

	private void WriteEvents(List<ActivityEvent> events)
	{
		checked
		{
			int i;
			for (i = 0; i + m_ActivityManager.MaxEventsPerBatch < events.Count; i += m_ActivityManager.MaxEventsPerBatch)
			{
				ActivityFeedGatherer.BatchWriteActivityEvents(events, i, m_ActivityManager.MaxEventsPerBatch);
			}
			ActivityFeedGatherer.BatchWriteActivityEvents(events, i, events.Count - i);
		}
	}

	private void WritePublishedEvents(List<ActivityEvent> events)
	{
		WriteEvents(events);
		MulticastPublishedEvents(events);
	}

	private void MulticastPublishedEvents(List<ActivityEvent> events)
	{
		if (events == null || events.Count == 0)
		{
			return;
		}
		List<long> list = new List<long>();
		foreach (ActivityEvent @event in events)
		{
			if (!list.Contains(@event.ATV.Owner.Id))
			{
				list.Add(@event.ATV.Owner.Id);
			}
		}
		ActivityFeedGatherer.GetUsersColleaguesAndRights(m_ActivityManager, list, out var _, out var colleaguesOfOwners);
		ActivityFeedGatherer.MulticastActivityEvents(m_ActivityManager, events, colleaguesOfOwners, out var eventsConsolidatedPerOwner);
		ActivityFeedGatherer.CollectActivityEventsToConsolidate(eventsConsolidatedPerOwner, out var eventsConsolidated);
		WriteEvents(eventsConsolidated);
	}

	private void GatherSocialComments(DateTime previousRunTime)
	{
		try
		{
			SocialCommentManager socialCommentManager = new SocialCommentManager(m_ActivityManager.UserProfileApplicationProxy, m_ActivityManager.PartitionID);
			int num = 0;
			SocialComment[] comments;
			do
			{
				List<ActivityEvent> list = new List<ActivityEvent>();
				comments = socialCommentManager.GetComments(previousRunTime, m_GathererRunTime, m_ActivityManager.MaxEventsPerBatch, num);
				if (comments.Length == 0)
				{
					break;
				}
				SocialComment[] array = comments;
				foreach (SocialComment socialComment in array)
				{
					if (socialComment != null)
					{
						ActivityEvent activityEvent = GenerateActivityEventForSocialComment(socialComment);
						if (activityEvent != null)
						{
							list.Add(activityEvent);
						}
					}
				}
				WritePublishedEvents(list);
				num = checked(num + comments.Length);
			}
			while (comments.Length >= m_ActivityManager.MaxEventsPerBatch);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1731554617u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererSocial.GatherSocialComments, Exception: {0}", ex);
		}
	}

	private ActivityEvent GenerateActivityEventForSocialComment(SocialComment sc)
	{
		try
		{
			if (sc == null)
			{
				throw new ArgumentNullException("sc");
			}
			ActivityType activityType = m_ActivityManager.ActivityTypes["NoteboardPosts"];
			if (m_ActivityManager.TenantSiteHostCompatibilityLevel15OrGreater)
			{
				try
				{
					SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem = new SPSocialPostDefinitionDataItem();
					sPSocialPostDefinitionDataItem.PlaceholderName = "{Content}";
					sPSocialPostDefinitionDataItem.ItemType = SPSocialPostDefinitionDataItemType.Document;
					sPSocialPostDefinitionDataItem.Uri = sc.Url;
					sPSocialPostDefinitionDataItem.Text = sc.Title;
					SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem2 = sPSocialPostDefinitionDataItem;
					SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem3 = new SPSocialPostDefinitionDataItem();
					sPSocialPostDefinitionDataItem3.PlaceholderName = "{Note}";
					sPSocialPostDefinitionDataItem3.ItemType = SPSocialPostDefinitionDataItemType.Text;
					sPSocialPostDefinitionDataItem3.Text = SPUtility.GetLocalizedString("$Resources:osrvcore,Microsoft_SharePoint_Microfeed_SharedDocumentFollowerPost_CustomAction_Name;", null, checked((uint)CultureInfo.CurrentUICulture.LCID));
					SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem4 = sPSocialPostDefinitionDataItem3;
					Uri noteBoardPageUri = GetNoteBoardPageUri(sc);
					if (noteBoardPageUri != null)
					{
						sPSocialPostDefinitionDataItem4.ItemType = SPSocialPostDefinitionDataItemType.Link;
						sPSocialPostDefinitionDataItem4.Uri = noteBoardPageUri;
					}
					SPSocialPostDefinitionData sPSocialPostDefinitionData = new SPSocialPostDefinitionData();
					sPSocialPostDefinitionData.Name = "Microsoft.SharePoint.Microfeed.NoteBoardPost";
					sPSocialPostDefinitionData.Items = new SPSocialPostDefinitionDataItem[2] { sPSocialPostDefinitionDataItem2, sPSocialPostDefinitionDataItem4 };
					SPSocialPostDefinitionData postDefinitionData = sPSocialPostDefinitionData;
					m_ActivityManager.AddActivityEventToUsersSocialFeedPosts(sc.Owner.AccountName, postDefinitionData);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1372823u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererSocial.GenerateActivityEventForInterestingSocialTag (Creating Social Feed Event), \r\n                                                 AccountName: {0}, Activity: {1}, ItemName: {2}, Exception: {3}.", sc.Owner.AccountName, activityType.ActivityTypeDisplayName, sc.Title, ex.Message);
				}
				return null;
			}
			MinimalPerson minimalPerson = new MinimalPerson(sc.Owner);
			ActivityTemplateVariable activityTemplateVariable = new ActivityTemplateVariable();
			activityTemplateVariable.PublishDate = sc.LastModifiedTime;
			activityTemplateVariable.Publisher = minimalPerson.CreateEntity(m_ActivityManager);
			activityTemplateVariable.Owner = minimalPerson.CreateEntity(m_ActivityManager);
			activityTemplateVariable.Link = Link.CreateLink(sc.Url.AbsoluteUri, sc.Title, null, null);
			string text = SafeHtmlWrapper.StripHtmlToPlainText(sc.Comment, includingNbsp: true, includingNCR: true);
			if (text.Length > 200)
			{
				text = text.Substring(0, 197) + "...";
			}
			activityTemplateVariable.Value = text;
			ActivityEvent activityEvent = new ActivityEvent(m_ActivityManager, activityType.ActivityTypeId, "user", sc.Owner.RecordId, isPublished: true);
			activityEvent.LastUpdateTime = activityTemplateVariable.PublishDate;
			activityEvent.ItemPrivacy = 1;
			activityEvent.ATV = activityTemplateVariable;
			activityEvent.SaveATV();
			return activityEvent;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1731554657u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererSocial.GenerateActivityEventForSocialComment, Exception: {0}", ex2);
			return null;
		}
	}

	private static Uri GetNoteBoardPageUri(SocialComment sc)
	{
		string text = sc.Url.ToString();
		Uri result = null;
		try
		{
			using SPSite sPSite = new SPSite(text);
			SPWeb sPWeb = null;
			using (sPWeb = sPSite.OpenWeb())
			{
				string additionalNodes = SPUrlUtility.CombineUrl(SPUtility.GetLayoutsFolder(sPWeb), string.Format(CultureInfo.InvariantCulture, "socialdataframe.aspx?Url={0}&Title={1}&mode=1", new object[2]
				{
					SPHttpUtility.UrlKeyValueEncode(text),
					SPHttpUtility.UrlKeyValueEncode(sc.Title)
				}));
				result = new Uri(SPUrlUtility.CombineUrl(sPWeb.Url, additionalNodes), UriKind.Absolute);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5768903u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ActivityFeedGathererSocial.GetNoteBoardPageUri - Could not get the site or web for list at {0}: {1}", text, ex.ToString());
		}
		return result;
	}

	private void GatherSocialRatings(DateTime previousRunTime)
	{
		try
		{
			SocialRatingManager socialRatingManager = new SocialRatingManager(m_ActivityManager.UserProfileApplicationProxy, m_ActivityManager.PartitionID);
			int num = 0;
			SocialRating[] ratings;
			do
			{
				List<ActivityEvent> list = new List<ActivityEvent>();
				ratings = socialRatingManager.GetRatings(previousRunTime, m_GathererRunTime, m_ActivityManager.MaxEventsPerBatch, num);
				if (ratings.Length == 0)
				{
					break;
				}
				SocialRating[] array = ratings;
				foreach (SocialRating socialRating in array)
				{
					if (socialRating != null)
					{
						ActivityEvent activityEvent = GenerateActivityEventForSocialRating(socialRating);
						if (activityEvent != null)
						{
							list.Add(activityEvent);
						}
					}
				}
				WritePublishedEvents(list);
				num = checked(num + ratings.Length);
			}
			while (ratings.Length >= m_ActivityManager.MaxEventsPerBatch);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1731554658u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererSocial.GatherSocialRatings, Exception: {0}", ex);
		}
	}

	private ActivityEvent GenerateActivityEventForSocialRating(SocialRating sr)
	{
		try
		{
			if (sr == null)
			{
				throw new ArgumentNullException("sr");
			}
			ActivityType activityType = m_ActivityManager.ActivityTypes["SocialRatings"];
			if (m_ActivityManager.TenantSiteHostCompatibilityLevel15OrGreater)
			{
				AddSocialRatingEventToUsersSocialFeedPosts(activityType, sr);
				return null;
			}
			MinimalPerson minimalPerson = new MinimalPerson(sr.Owner);
			ActivityTemplateVariable activityTemplateVariable = new ActivityTemplateVariable();
			activityTemplateVariable.PublishDate = sr.LastModifiedTime;
			activityTemplateVariable.Publisher = minimalPerson.CreateEntity(m_ActivityManager);
			activityTemplateVariable.Owner = minimalPerson.CreateEntity(m_ActivityManager);
			activityTemplateVariable.Link = Link.CreateLink(sr.Url.AbsoluteUri, sr.Title, null, null);
			activityTemplateVariable.Value = sr.Rating.ToString(CultureInfo.InvariantCulture);
			activityTemplateVariable.Name = 5.ToString(CultureInfo.InvariantCulture);
			ActivityEvent activityEvent = new ActivityEvent(m_ActivityManager, activityType.ActivityTypeId, "user", sr.Owner.RecordId, isPublished: true);
			activityEvent.LastUpdateTime = activityTemplateVariable.PublishDate;
			activityEvent.ItemPrivacy = 1;
			activityEvent.ATV = activityTemplateVariable;
			activityEvent.SaveATV();
			return activityEvent;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1731554659u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererSocial.GenerateActivityEventForSocialComment, Exception: {0}", ex);
			return null;
		}
	}

	private void AddSocialRatingEventToUsersSocialFeedPosts(ActivityType activityType, SocialRating sr)
	{
		try
		{
			SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem = new SPSocialPostDefinitionDataItem();
			sPSocialPostDefinitionDataItem.PlaceholderName = "{Link}";
			sPSocialPostDefinitionDataItem.ItemType = SPSocialPostDefinitionDataItemType.Document;
			sPSocialPostDefinitionDataItem.Uri = sr.Url;
			sPSocialPostDefinitionDataItem.Text = sr.Title;
			SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem2 = sPSocialPostDefinitionDataItem;
			SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem3 = new SPSocialPostDefinitionDataItem();
			sPSocialPostDefinitionDataItem3.PlaceholderName = "{Rating}";
			sPSocialPostDefinitionDataItem3.ItemType = SPSocialPostDefinitionDataItemType.Text;
			sPSocialPostDefinitionDataItem3.Text = sr.Rating.ToString(CultureInfo.InvariantCulture);
			SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem4 = sPSocialPostDefinitionDataItem3;
			SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem5 = new SPSocialPostDefinitionDataItem();
			sPSocialPostDefinitionDataItem5.PlaceholderName = "{MaximumRating}";
			sPSocialPostDefinitionDataItem5.ItemType = SPSocialPostDefinitionDataItemType.Text;
			sPSocialPostDefinitionDataItem5.Text = 5.ToString(CultureInfo.InvariantCulture);
			SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem6 = sPSocialPostDefinitionDataItem5;
			SPSocialPostDefinitionData sPSocialPostDefinitionData = new SPSocialPostDefinitionData();
			sPSocialPostDefinitionData.Name = "Microsoft.SharePoint.Microfeed.ContentRatingPost";
			sPSocialPostDefinitionData.Items = new SPSocialPostDefinitionDataItem[3] { sPSocialPostDefinitionDataItem2, sPSocialPostDefinitionDataItem4, sPSocialPostDefinitionDataItem6 };
			SPSocialPostDefinitionData postDefinitionData = sPSocialPostDefinitionData;
			m_ActivityManager.AddActivityEventToUsersSocialFeedPosts(sr.Owner.AccountName, postDefinitionData);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1372824u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererSocial.AddSocialRatingEventToUsersSocialFeedPosts (Creating Social Feed Event), \r\n                                         AccountName: {0}, Activity: {1}, ItemName: {2}, Exception: {3}.", sr.Owner.AccountName, activityType.ActivityTypeDisplayName, sr.Title, ex.Message);
		}
	}

	private void GatherSocialTags(DateTime previousRunTime)
	{
		checked
		{
			try
			{
				SocialTagManager socialTagManager = new SocialTagManager(m_ActivityManager.UserProfileApplicationProxy, m_ActivityManager.PartitionID);
				socialTagManager.UseLazyTermBinding = true;
				int num = 0;
				SocialTag[] tags;
				do
				{
					List<ActivityEvent> list = new List<ActivityEvent>();
					tags = socialTagManager.GetTags(previousRunTime, m_GathererRunTime, m_ActivityManager.MaxEventsPerBatch, num);
					if (tags.Length == 0)
					{
						break;
					}
					GatherInterestingSocialTags(tags);
					List<SocialTag> list2 = new List<SocialTag>(tags);
					while (list2.Count > 0)
					{
						List<SocialTag> list3 = new List<SocialTag>();
						list3.Add(list2[0]);
						list2.RemoveAt(0);
						for (int num2 = list2.Count - 1; num2 >= 0; num2--)
						{
							if (list3[0].Owner.RecordId.Equals(list2[num2].Owner.RecordId) && list3[0].Url.Equals(list2[num2].Url))
							{
								list3.Add(list2[num2]);
								list2.RemoveAt(num2);
							}
						}
						ActivityEvent activityEvent = GenerateActivityEventForSocialTags(list3);
						if (activityEvent != null)
						{
							list.Add(activityEvent);
						}
					}
					WritePublishedEvents(list);
					num += tags.Length;
				}
				while (tags.Length >= m_ActivityManager.MaxEventsPerBatch);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1731554660u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererSocial.GatherSocialTags, Exception: {0}", ex);
			}
		}
	}

	private ActivityEvent GenerateActivityEventForSocialTags(List<SocialTag> tags)
	{
		try
		{
			if (tags == null)
			{
				throw new ArgumentNullException("tags");
			}
			if (tags.Count == 0)
			{
				throw new InvalidOperationException();
			}
			if (tags.Count == 1)
			{
				return GenerateActivityEventForSocialTag(tags[0]);
			}
			UserProfile owner = tags[0].Owner;
			Uri url = tags[0].Url;
			for (int i = 1; i < tags.Count; i = checked(i + 1))
			{
				if (!owner.RecordId.Equals(tags[i].Owner.RecordId) || !url.Equals(tags[i].Url))
				{
					throw new InvalidOperationException();
				}
			}
			if (m_ActivityManager.TenantSiteHostCompatibilityLevel15OrGreater)
			{
				foreach (SocialTag tag in tags)
				{
					GenerateActivityEventForSocialTag(tag);
				}
				return null;
			}
			ActivityType activityType = m_ActivityManager.ActivityTypes["SocialTaggingByColleague"];
			MinimalPerson minimalPerson = new MinimalPerson(owner);
			DateTime publishDate = DateTime.MinValue;
			string name = null;
			foreach (SocialTag tag2 in tags)
			{
				if (publishDate.CompareTo(tag2.LastModifiedTime) < 1)
				{
					publishDate = tag2.LastModifiedTime;
					name = tag2.Title;
				}
			}
			List<Link> list = new List<Link>();
			foreach (SocialTag tag3 in tags)
			{
				list.Add(CreateLinkForSocialTag(tag3));
			}
			ActivityTemplateVariable activityTemplateVariable = new ActivityTemplateVariable();
			activityTemplateVariable.PublishDate = publishDate;
			activityTemplateVariable.Publisher = minimalPerson.CreateEntity(m_ActivityManager);
			activityTemplateVariable.Owner = minimalPerson.CreateEntity(m_ActivityManager);
			activityTemplateVariable.Link = Link.CreateLink(url.AbsoluteUri, name, null, null);
			activityTemplateVariable.List = new List();
			activityTemplateVariable.List.Items = list.ToArray();
			activityTemplateVariable.List.Size = list.Count;
			activityTemplateVariable.List.Separator = StringResourceManager.GetString(LocStringId.ActivityFeedListItemSeparatorComma);
			ActivityEvent activityEvent = new ActivityEvent(m_ActivityManager, activityType.ActivityTypeId, "user", owner.RecordId, isPublished: true);
			activityEvent.LastUpdateTime = activityTemplateVariable.PublishDate;
			activityEvent.ItemPrivacy = 1;
			activityEvent.ATV = activityTemplateVariable;
			activityEvent.SaveATV();
			return activityEvent;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1731554661u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererSocial.GenerateActivityEventForSocialTags, Exception: {0}", ex);
			return null;
		}
	}

	private ActivityEvent GenerateActivityEventForSocialTag(SocialTag tag)
	{
		try
		{
			if (tag == null)
			{
				throw new ArgumentNullException("tag");
			}
			ActivityType activityType = m_ActivityManager.ActivityTypes["SocialTaggingByColleague"];
			if (m_ActivityManager.TenantSiteHostCompatibilityLevel15OrGreater)
			{
				AddSocialTaggingEventToUsersSocialFeedPosts(activityType, tag);
				return null;
			}
			MinimalPerson minimalPerson = new MinimalPerson(tag.Owner);
			ActivityTemplateVariable activityTemplateVariable = new ActivityTemplateVariable();
			activityTemplateVariable.PublishDate = tag.LastModifiedTime;
			activityTemplateVariable.Publisher = minimalPerson.CreateEntity(m_ActivityManager);
			activityTemplateVariable.Owner = minimalPerson.CreateEntity(m_ActivityManager);
			activityTemplateVariable.Link = Link.CreateLink(tag.Url.AbsoluteUri, tag.Title, null, null);
			activityTemplateVariable.Link2 = CreateLinkForSocialTag(tag);
			ActivityEvent activityEvent = new ActivityEvent(m_ActivityManager, activityType.ActivityTypeId, "user", tag.Owner.RecordId, isPublished: true);
			activityEvent.LastUpdateTime = activityTemplateVariable.PublishDate;
			activityEvent.ItemPrivacy = 1;
			activityEvent.ATV = activityTemplateVariable;
			activityEvent.SaveATV();
			return activityEvent;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1731554662u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererSocial.GenerateActivityEventForSocialTag, Exception: {0}", ex);
			return null;
		}
	}

	private void AddSocialTaggingEventToUsersSocialFeedPosts(ActivityType activityType, SocialTag tag)
	{
		try
		{
			if (tag.Term.TermSet == tag.Term.TermStore.HashTagsTermSet)
			{
				Uri tagProfileUrl = Microsoft.Office.Server.SocialData.SocialDataGlobal.GetTagProfileUrl(m_ActivityManager.UserProfileApplicationProxy, m_ActivityManager.PartitionID, tag.TermID);
				SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem = new SPSocialPostDefinitionDataItem();
				sPSocialPostDefinitionDataItem.PlaceholderName = "{Content}";
				sPSocialPostDefinitionDataItem.ItemType = SPSocialPostDefinitionDataItemType.Document;
				sPSocialPostDefinitionDataItem.Uri = tag.Url;
				sPSocialPostDefinitionDataItem.Text = tag.Title;
				SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem2 = sPSocialPostDefinitionDataItem;
				SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem3 = new SPSocialPostDefinitionDataItem();
				sPSocialPostDefinitionDataItem3.PlaceholderName = "{Tag}";
				sPSocialPostDefinitionDataItem3.ItemType = SPSocialPostDefinitionDataItemType.Tag;
				sPSocialPostDefinitionDataItem3.TagGuid = tag.TermID;
				sPSocialPostDefinitionDataItem3.Uri = tagProfileUrl;
				sPSocialPostDefinitionDataItem3.Text = tag.InputTermLabel;
				SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem4 = sPSocialPostDefinitionDataItem3;
				SPSocialPostDefinitionData sPSocialPostDefinitionData = new SPSocialPostDefinitionData();
				sPSocialPostDefinitionData.Name = "Microsoft.SharePoint.Microfeed.ItemTaggedPost";
				sPSocialPostDefinitionData.Items = new SPSocialPostDefinitionDataItem[2] { sPSocialPostDefinitionDataItem2, sPSocialPostDefinitionDataItem4 };
				SPSocialPostDefinitionData postDefinitionData = sPSocialPostDefinitionData;
				m_ActivityManager.AddActivityEventToUsersSocialFeedPosts(tag.Owner.AccountName, postDefinitionData);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1372826u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererSocial.AddSocialTaggingEventToUsersSocialFeedPosts (Creating Social Feed Event), \r\n                                          AccountName: {0}, Activity: {1}, ItemName: {2}, TagName: {3}, Exception: {4}.", tag.Owner.AccountName, activityType.ActivityTypeDisplayName, tag.InputTermLabel, tag.Term, ex.Message);
		}
	}

	private Link CreateLinkForSocialTag(SocialTag tag)
	{
		Uri tagProfileUrl = Microsoft.Office.Server.SocialData.SocialDataGlobal.GetTagProfileUrl(m_ActivityManager.UserProfileApplicationProxy, m_ActivityManager.PartitionID, tag.TermID);
		string href = ((tagProfileUrl != null) ? tagProfileUrl.AbsoluteUri : string.Empty);
		return Link.CreateLink(href, tag.InputTermLabel, null, null);
	}

	private void GatherInterestingSocialTags(SocialTag[] tags)
	{
		try
		{
			if (tags == null)
			{
				throw new ArgumentNullException("tags");
			}
			if (tags.Length == 0)
			{
				throw new InvalidOperationException();
			}
			List<ActivityEvent> list = new List<ActivityEvent>();
			string text = string.Empty;
			foreach (SocialTag socialTag in tags)
			{
				text += socialTag.TermID.ToString();
				text += ";";
			}
			if (text.EndsWith(";", StringComparison.OrdinalIgnoreCase))
			{
				text = text.Substring(0, checked(text.Length - 1));
			}
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				string dbSchema;
				SqlSession profileDatabaseSqlSession = m_ActivityManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_ActivityManager.PartitionID, out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, "profile_GetInterestedUsers");
				sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_ActivityManager.PartitionID;
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				sqlCommand.Parameters.Add("@terms", SqlDbType.NVarChar).Value = text;
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				if (sqlDataReader.HasRows)
				{
					int ordinal = sqlDataReader.GetOrdinal("RecordID");
					int ordinal2 = sqlDataReader.GetOrdinal("TermID");
					while (sqlDataReader.Read())
					{
						long @int = sqlDataReader.GetInt64(ordinal);
						Guid guid = sqlDataReader.GetGuid(ordinal2);
						foreach (SocialTag socialTag2 in tags)
						{
							if (socialTag2.TermID == guid && socialTag2.Owner.RecordId != @int)
							{
								ActivityEvent activityEvent = GenerateActivityEventForInterestingSocialTag(@int, socialTag2);
								if (activityEvent != null)
								{
									list.Add(activityEvent);
								}
							}
						}
					}
				}
			}
			if (list.Count != 0)
			{
				WriteEvents(list);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1731554663u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererSocial.GatherInterestingSocialTags, Exception: {0}", ex);
		}
	}

	private ActivityEvent GenerateActivityEventForInterestingSocialTag(long recordID, SocialTag tag)
	{
		try
		{
			if (tag == null)
			{
				throw new ArgumentNullException("tag");
			}
			ActivityType activityType = m_ActivityManager.ActivityTypes["SocialTaggingByAnyone"];
			if (m_ActivityManager.TenantSiteHostCompatibilityLevel15OrGreater)
			{
				AddSocialTaggingEventToUsersSocialFeedPosts(activityType, tag);
				return null;
			}
			MinimalPerson minimalPerson = new MinimalPerson(tag.Owner);
			MinimalPerson minimalPerson2 = new MinimalPerson(m_ActivityManager.PartitionID, recordID);
			ActivityTemplateVariable activityTemplateVariable = new ActivityTemplateVariable();
			activityTemplateVariable.PublishDate = tag.LastModifiedTime;
			activityTemplateVariable.Publisher = minimalPerson.CreateEntity(m_ActivityManager);
			activityTemplateVariable.Owner = minimalPerson2.CreateEntity(m_ActivityManager);
			activityTemplateVariable.Link = Link.CreateLink(tag.Url.AbsoluteUri, tag.Title, null, null);
			activityTemplateVariable.Link2 = CreateLinkForSocialTag(tag);
			ActivityEvent activityEvent = new ActivityEvent(m_ActivityManager, activityType.ActivityTypeId, "user", minimalPerson2.RecordId, isPublished: false);
			activityEvent.LastUpdateTime = activityTemplateVariable.PublishDate;
			activityEvent.ItemPrivacy = 16;
			activityEvent.ATV = activityTemplateVariable;
			activityEvent.SaveATV();
			return activityEvent;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1731554664u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererSocial.GenerateActivityEventForInterestingSocialTag, Exception: {0}", ex);
			return null;
		}
	}
}
