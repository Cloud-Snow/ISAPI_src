using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using System.ServiceModel.Syndication;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.SocialData;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEvent" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ActivityEventsCollection : IEnumerable<ActivityEvent>, IEnumerable
{
	private ActivityManager m_objManager;

	private List<ActivityEvent> m_ActivityEvents;

	private bool m_isPublished;

	private long m_publisherEntityId = -1L;

	private string m_publisher = string.Empty;

	private DateTime m_MinEventTime;

	private int m_MaxNumEvents;

	private List<long> m_TypesToSecurityTrim;

	private int m_AsSeenBy;

	/// <summary>Gets a count of ActivityEvent objects in the collection.</summary>
	public int Count
	{
		get
		{
			if (m_ActivityEvents == null)
			{
				return 0;
			}
			return m_ActivityEvents.Count;
		}
	}

	internal void Initialize(ActivityManager objManager, long publisherEntityId, string publisherAccountName, bool isPublished, DateTime minEventTime, int maxEvents, int asSeenBy)
	{
		if (objManager == null)
		{
			throw new ArgumentNullException("objManager");
		}
		if (isPublished && publisherEntityId == -1 && objManager.FeedToGet != Microsoft.Office.Server.ActivityFeed.FeedType.Microfeed)
		{
			throw new ArgumentNullException("publisherEntityId");
		}
		if (isPublished && string.IsNullOrEmpty(publisherAccountName) && (m_objManager.FeedToGet & Microsoft.Office.Server.ActivityFeed.FeedType.Microfeed) != 0)
		{
			throw new ArgumentNullException("publisherAccountName");
		}
		if (!isPublished && asSeenBy != 1073741824)
		{
			throw new ArgumentException("As seen by is only supported if querying published events for current user", "asSeenBy");
		}
		if (isPublished && asSeenBy != 1073741824 && publisherEntityId != objManager.CurrentUserId)
		{
			throw new ArgumentException("As seen by is only supported if querying published events for current user", "asSeenBy");
		}
		m_objManager = objManager;
		m_ActivityEvents = new List<ActivityEvent>();
		m_publisherEntityId = publisherEntityId;
		m_publisher = publisherAccountName;
		m_isPublished = isPublished;
		if (m_objManager.MinEventTime.CompareTo(minEventTime) > 0)
		{
			throw new ArgumentException("minEventTime less than minimum allowed");
		}
		m_MinEventTime = minEventTime;
		m_AsSeenBy = asSeenBy;
		if (maxEvents == -1)
		{
			m_MaxNumEvents = m_objManager.MaxBatchSizeRead;
		}
		else
		{
			m_MaxNumEvents = maxEvents;
		}
	}

	internal void Populate()
	{
		Populate(fSkipSecurityTrim: false);
	}

	internal void Populate(bool fSkipSecurityTrim)
	{
		if ((m_objManager.FeedToGet & Microsoft.Office.Server.ActivityFeed.FeedType.ActivityFeed) != 0)
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_objManager.m_UPAProxy.GetProfileDatabaseSqlSession(m_objManager.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, m_isPublished ? "activityFeed_GetActivityEventsPublished" : "activityFeed_GetActivityEventsConsolidated");
			if (!m_isPublished)
			{
				SqlParameter sqlParameter = null;
				sqlParameter = sqlCommand.Parameters.Add(Microsoft.Office.Server.ActivityFeed.ActivityEventSchema.MappingPublished[0].SProcParam, Microsoft.Office.Server.ActivityFeed.ActivityEventSchema.MappingPublished[0].DatabaseType);
				sqlParameter.Value = m_objManager.PartitionID;
				sqlParameter = sqlCommand.Parameters.Add(Microsoft.Office.Server.ActivityFeed.ActivityEventSchema.MappingPublished[3].SProcParam, Microsoft.Office.Server.ActivityFeed.ActivityEventSchema.MappingPublished[3].DatabaseType);
				sqlParameter.Value = m_objManager.CurrentUserId;
			}
			else
			{
				SqlParameter sqlParameter2 = null;
				sqlParameter2 = sqlCommand.Parameters.Add("@viewerPartitionId", SqlDbType.UniqueIdentifier);
				sqlParameter2.Value = m_objManager.PartitionID;
				sqlParameter2 = sqlCommand.Parameters.Add("@viewerEntityId", SqlDbType.BigInt);
				sqlParameter2.Value = m_objManager.CurrentUserId;
				sqlParameter2 = sqlCommand.Parameters.Add("@publisherPartitionId", SqlDbType.UniqueIdentifier);
				sqlParameter2.Value = m_objManager.PartitionID;
				sqlParameter2 = sqlCommand.Parameters.Add("@publisherEntityId", SqlDbType.BigInt);
				sqlParameter2.Value = m_publisherEntityId;
				if (m_publisherEntityId == m_objManager.CurrentUserId && m_AsSeenBy != 1073741824)
				{
					sqlParameter2 = sqlCommand.Parameters.Add("@viewerRights", SqlDbType.Int);
					sqlParameter2.Value = ((m_AsSeenBy >= 16) ? 16 : 0) | ((m_AsSeenBy >= 8) ? 8 : 0) | ((m_AsSeenBy >= 4) ? 4 : 0) | ((m_AsSeenBy >= 2) ? 2 : 0) | ((m_AsSeenBy >= 1) ? 1 : 0);
				}
			}
			sqlCommand.Parameters.Add("@useStoredPreferences", SqlDbType.Bit).Value = true;
			sqlCommand.Parameters.Add("@minEventTime", SqlDbType.DateTime).Value = m_MinEventTime;
			sqlCommand.Parameters.Add("@batchSize", SqlDbType.Int).Value = m_MaxNumEvents;
			sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				if (sqlDataReader == null)
				{
					return;
				}
				if (sqlDataReader.HasRows)
				{
					while (sqlDataReader.Read())
					{
						ActivityEvent activityEvent = new ActivityEvent(m_objManager, sqlDataReader, m_isPublished);
						Add(activityEvent);
					}
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1698183033u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityEventsCollection, Exception: {0}: {1}", sqlCommand.Parameters["@CorrelationId"].Value.ToString(), ex);
				throw new InvalidGetOperationException("ActivityEventsCollection, Exception", ex);
			}
			if (!fSkipSecurityTrim)
			{
				SecurityTrim();
			}
		}
		if ((m_objManager.FeedToGet & Microsoft.Office.Server.ActivityFeed.FeedType.Microfeed) != 0)
		{
			AddMicrofeedsToActivityEventsCollection();
		}
	}

	private void AddMicrofeedsToActivityEventsCollection()
	{
		try
		{
			SPMicrofeedManager sPMicrofeedManager = null;
			if (m_isPublished && !string.IsNullOrEmpty(m_publisher))
			{
				sPMicrofeedManager = new SPMicrofeedManager(m_publisher, m_objManager.PartitionID, m_objManager.ServiceContext, Microsoft.Office.Server.Microfeed.SocialAdminCapability.SkipAdminCheck);
			}
			else
			{
				UserProfile currentUser = m_objManager.CurrentUser;
				sPMicrofeedManager = new SPMicrofeedManager(currentUser, m_objManager.ServiceContext, Microsoft.Office.Server.Microfeed.SocialAdminCapability.SkipAdminCheck);
			}
			SPMicrofeedThreadCollection sPMicrofeedThreadCollection = null;
			SPMicrofeedRetrievalOptions sPMicrofeedRetrievalOptions = new SPMicrofeedRetrievalOptions();
			sPMicrofeedRetrievalOptions.IncludedTypes = MicroBlogType.RootPost;
			sPMicrofeedRetrievalOptions.PostDefinitionFilter.Add("Microsoft.SharePoint.Microfeed.UserPost");
			sPMicrofeedRetrievalOptions.NewerThan = m_MinEventTime;
			sPMicrofeedRetrievalOptions.ThreadCount = m_MaxNumEvents;
			sPMicrofeedRetrievalOptions.ContentFormattingOption = SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithValues_NoHrefs;
			sPMicrofeedRetrievalOptions.ContentOnly = true;
			sPMicrofeedRetrievalOptions.DropAllSecurityTrimmablePosts = true;
			sPMicrofeedThreadCollection = (m_isPublished ? sPMicrofeedManager.GetMyPublishedFeed(sPMicrofeedRetrievalOptions, SPMicrofeedRetrievalOptions.MicrofeedPublishedFeedType.Recent) : sPMicrofeedManager.GetMyConsolidatedFeed(sPMicrofeedRetrievalOptions));
			foreach (SPMicrofeedThread item in sPMicrofeedThreadCollection)
			{
				if (item.RootPost.Author.EntityType == MicroBlogEntityType.User && !string.IsNullOrWhiteSpace(item.RootPost.Content))
				{
					ActivityEvent activityEvent = new ActivityEvent(m_objManager, item.RootPost, m_isPublished);
					if (activityEvent.ATV != null)
					{
						Add(activityEvent);
					}
				}
			}
			m_ActivityEvents.Sort(CompareEventsByPublishDate);
		}
		catch (MicrofeedException ex)
		{
			ULS.SendTraceTag(897670u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityEventsCollection.Populate failed to get Microfeed, Published: {0}, Exception: {1}", m_isPublished, ex);
		}
	}

	private static int CompareEventsByPublishDate(ActivityEvent x, ActivityEvent y)
	{
		if (!y.PublishDate.HasValue)
		{
			return -1;
		}
		if (!x.PublishDate.HasValue)
		{
			return 1;
		}
		return DateTime.Compare(y.PublishDate.Value, x.PublishDate.Value);
	}

	private void SecurityTrim()
	{
		if (Count == 0)
		{
			return;
		}
		List<Uri> list = new List<Uri>();
		using (IEnumerator<ActivityEvent> enumerator = GetEnumerator())
		{
			while (enumerator.MoveNext())
			{
				ActivityEvent current = enumerator.Current;
				if (!ShouldSecurityTrim(current))
				{
					continue;
				}
				if (current.ATV.Link != null)
				{
					list.Add(current.ATV.Link.Url);
				}
				if (current.ATV.Link2 != null)
				{
					list.Add(current.ATV.Link2.Url);
				}
				if (current.LinksList != null && current.LinksList.Count > 0)
				{
					list.AddRange(current.LinksList.ConvertAll((Link link) => link.Url));
				}
			}
		}
		if (list.Count == 0)
		{
			return;
		}
		List<Uri> list2 = Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmer.GetTrimmer(m_objManager.UserProfileApplicationProxy, m_objManager.PartitionID).Trim(list);
		if (list.Count == list2.Count)
		{
			return;
		}
		checked
		{
			for (int num = Count - 1; num >= 0; num--)
			{
				ActivityEvent activityEvent = m_ActivityEvents[num];
				if (ShouldSecurityTrim(activityEvent))
				{
					if (activityEvent.ATV.Link != null && !list2.Contains(activityEvent.ATV.Link.Url))
					{
						RemoveAt(num);
					}
					else if (activityEvent.ATV.Link2 != null && !list2.Contains(activityEvent.ATV.Link2.Url))
					{
						RemoveAt(num);
					}
					else if (activityEvent.LinksList != null && activityEvent.LinksList.Count > 0)
					{
						for (int num2 = activityEvent.LinksList.Count - 1; num2 >= 0; num2--)
						{
							if (!list2.Contains(activityEvent.LinksList[num2].Url))
							{
								activityEvent.LinksList.RemoveAt(num2);
							}
						}
						if (activityEvent.LinksList.Count == 0)
						{
							RemoveAt(num);
						}
						else if (activityEvent.LinksList.Count != activityEvent.ATV.List.Items.Length)
						{
							activityEvent.SaveATV();
						}
					}
				}
			}
		}
	}

	private bool ShouldSecurityTrim(ActivityEvent activityEvent)
	{
		if (activityEvent == null)
		{
			return false;
		}
		if (m_TypesToSecurityTrim == null)
		{
			List<long> list = new List<long>();
			int[] typeIndexesToSecurityTrim = Microsoft.Office.Server.ActivityFeed.ActivityFeedTypes.TypeIndexesToSecurityTrim;
			foreach (int num in typeIndexesToSecurityTrim)
			{
				list.Add(m_objManager.ActivityTypes[Microsoft.Office.Server.ActivityFeed.ActivityFeedTypes.ActivityFeedTypeNames[num]].ActivityTypeId);
			}
			m_TypesToSecurityTrim = list;
		}
		return m_TypesToSecurityTrim.Contains(activityEvent.ActivityTypeId);
	}

	internal ActivityEventsCollection(ActivityManager objManager, long publisherEntityId, string publisherAccountName, bool isPublished, DateTime minEventTime, int maxEvents, int asSeenBy, bool fSkipSecurityTrim)
	{
		Initialize(objManager, publisherEntityId, publisherAccountName, isPublished, minEventTime, maxEvents, asSeenBy);
		Populate(fSkipSecurityTrim);
		SPUserEngagement.WriteLog("RequestSocialUsingActivityFeed");
	}

	internal ActivityEventsCollection(ActivityManager objManager, long publisherEntityId, string publisherAccountName, bool isPublished, DateTime minEventTime, int maxEvents, int asSeenBy)
		: this(objManager, publisherEntityId, publisherAccountName, isPublished, minEventTime, maxEvents, asSeenBy, fSkipSecurityTrim: false)
	{
	}

	internal ActivityEventsCollection(ActivityManager objManager, long publisherEntityId, string publisherAccountName, bool isPublished, DateTime minEventTime, int maxEvents)
		: this(objManager, publisherEntityId, publisherAccountName, isPublished, minEventTime, maxEvents, 1073741824)
	{
	}

	internal ActivityEventsCollection(ActivityManager objManager, long publisherEntityId, string publisherAccountName, bool isPublished, DateTime minEventTime)
		: this(objManager, publisherEntityId, publisherAccountName, isPublished, minEventTime, -1, 1073741824)
	{
	}

	/// <summary>Removes all <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEvent" /> objects from the collection.</summary>
	public void Clear()
	{
		for (int i = 0; i < m_ActivityEvents.Count; i = checked(i + 1))
		{
			m_ActivityEvents[i].Dispose();
		}
		m_ActivityEvents.Clear();
	}

	/// <summary>Clears the items and repopulates this collection from the social database.</summary>
	public void Refresh()
	{
		Clear();
		Populate();
	}

	/// <summary>Creates a new ActivityEvent object, adds it to the collection, and returns it.</summary>
	/// <param name="activityType">The ActivityType of the event.</param>
	public ActivityEvent Create(ActivityType activityType)
	{
		m_objManager.ThrowIfNotAdmin();
		if (activityType == null)
		{
			throw new ArgumentNullException("activityType");
		}
		ActivityEvent activityEvent = new ActivityEvent(m_objManager, activityType.ActivityTypeId, "user", m_objManager.CurrentUserId, isPublished: false);
		Add(activityEvent);
		return activityEvent;
	}

	internal void Add(ActivityEvent activityEvent)
	{
		if (!m_ActivityEvents.Contains(activityEvent))
		{
			m_ActivityEvents.Add(activityEvent);
		}
	}

	/// <summary>Removes the specified ActivityEvent from the collection, but not from the social database. </summary>
	/// <param name="activityEvent">The ActivityEvent to remove from the collection.</param>
	public void Remove(ActivityEvent activityEvent)
	{
		if (m_ActivityEvents == null)
		{
			throw new InvalidDeleteOperationException("Object is either not bound to or has changed within the database.");
		}
		int num = m_ActivityEvents.IndexOf(activityEvent);
		if (num < 0 || num >= m_ActivityEvents.Count)
		{
			throw new ArgumentOutOfRangeException();
		}
		RemoveAt(num);
	}

	internal void RemoveAt(int i)
	{
		if (m_ActivityEvents == null)
		{
			throw new InvalidDeleteOperationException("Object is either not bound to or has changed within the database.");
		}
		if (i < 0 || i >= m_ActivityEvents.Count)
		{
			throw new ArgumentOutOfRangeException();
		}
		ActivityEvent activityEvent = m_ActivityEvents[i];
		m_ActivityEvents.RemoveAt(i);
		activityEvent?.Dispose();
	}

	/// <summary>Commits all changes to this collection to the social database.</summary>
	public void Commit()
	{
		m_objManager.ThrowIfNotAdmin();
		if (m_ActivityEvents != null)
		{
			for (int i = 0; i < m_ActivityEvents.Count; i = checked(i + 1))
			{
				m_ActivityEvents[i].Commit();
			}
		}
	}

	/// <summary>Creates a new syndication feed but does not fill it with any items.</summary>
	/// <param name="ct">The ContentType associated with the items in this feed.</param>
	public SyndicationFeed CreateFeed(ContentType ct)
	{
		SyndicationFeed syndicationFeed = new SyndicationFeed();
		string text = m_objManager.MaxTimeToLiveSeconds.ToString((IFormatProvider)m_objManager.CultureInfo.GetFormat(typeof(NumberFormatInfo)));
		syndicationFeed.Title = new TextSyndicationContent(Microsoft.Office.Server.ActivityFeed.Utilities.GetFeedTitle());
		syndicationFeed.LastUpdatedTime = DateTime.UtcNow;
		if (!string.IsNullOrEmpty(text))
		{
			syndicationFeed.ElementExtensions.Add("TTL", "AF", text);
		}
		syndicationFeed.Copyright = new TextSyndicationContent(Microsoft.Office.Server.ActivityFeed.Utilities.GetFeedCopyright());
		return syndicationFeed;
	}

	/// <summary>Fills the specified syndication feed with the items from this collection.</summary>
	/// <param name="feed">The syndication feed that is to be filled with the events in this collection.</param>
	/// <param name="activityTypes">A collection of <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> objects associated with the events in this collection.</param>
	/// <param name="ct">The ContentType associated with the items in this feed.</param>
	public void FillFeed(SyndicationFeed feed, ActivityTypesCollection activityTypes, ContentType ct)
	{
		if (feed == null)
		{
			throw new ArgumentNullException("feed");
		}
		if (activityTypes == null)
		{
			throw new ArgumentNullException("activityTypes");
		}
		if (m_ActivityEvents == null)
		{
			throw new InvalidGetOperationException("Object is either not bound to or has changed within the database.");
		}
		List<SyndicationItem> list = new List<SyndicationItem>();
		for (int i = 0; i < m_ActivityEvents.Count; i = checked(i + 1))
		{
			try
			{
				SyndicationItem syndicationItem = m_ActivityEvents[i].CreateSyndicationItem(activityTypes, ct);
				if (syndicationItem != null)
				{
					list.Add(syndicationItem);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1714911590u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception in ActivityEvent.FillFeed(): {0}", ex);
			}
		}
		feed.Items = list;
	}

	/// <summary>Creates a new syndication feed and fills it with the items in this collection.</summary>
	/// <param name="activityTypes">A collection of <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> objects associated with the activity events in this collection.</param>
	/// <param name="ct">The ContentType associated with the items in this feed.</param>
	public SyndicationFeed CreateAndFillFeed(ActivityTypesCollection activityTypes, ContentType ct)
	{
		if (activityTypes == null)
		{
			throw new ArgumentNullException("activityTypes");
		}
		SyndicationFeed syndicationFeed = CreateFeed(ct);
		FillFeed(syndicationFeed, activityTypes, ct);
		return syndicationFeed;
	}

	/// <summary>Gets an enumerator for iterating through the elements in this collection.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<ActivityEvent> GetEnumerator()
	{
		if (m_ActivityEvents == null)
		{
			throw new InvalidGetOperationException("Object is either not bound to or has changed within the database.");
		}
		return m_ActivityEvents.GetEnumerator();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator IEnumerable.GetEnumerator()
	{
		if (m_ActivityEvents == null)
		{
			throw new InvalidGetOperationException("Object is either not bound to or has changed within the database.");
		}
		return ((IEnumerable)m_ActivityEvents).GetEnumerator();
	}
}
