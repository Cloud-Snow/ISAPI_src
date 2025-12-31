using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Infrastructure;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.Social;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.ActivityFeed;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class ActivityFeedGathererProfile
{
	private ActivityManager m_objManager;

	private Dictionary<long, MinimalPerson> m_ownersOfProfileChanges;

	private Dictionary<long, List<MinimalPerson>> m_colleaguesOfOwnersOfProfileChanges;

	private Microsoft.Office.Server.ActivityFeed.PivotSwitch m_eventsPublished;

	private Dictionary<long, List<ActivityEvent>> m_eventsConsolidatedPerOwner;

	private List<ActivityEvent> m_eventsToTryToMulticast;

	private DateTime m_GathererRunTime;

	private void ReInitialize()
	{
		m_ownersOfProfileChanges = new Dictionary<long, MinimalPerson>();
		m_colleaguesOfOwnersOfProfileChanges = new Dictionary<long, List<MinimalPerson>>();
		m_eventsPublished = new Microsoft.Office.Server.ActivityFeed.PivotSwitch();
		m_eventsConsolidatedPerOwner = new Dictionary<long, List<ActivityEvent>>();
		m_eventsToTryToMulticast = null;
		m_GathererRunTime = DateTime.UtcNow;
	}

	internal ActivityFeedGathererProfile(ActivityManager objManager)
	{
		m_objManager = objManager;
		m_GathererRunTime = DateTime.UtcNow;
	}

	internal static UserProfileChangeQuery CreateUserProfileQuery(ActivityManager actManager, long latestLastEventId, DateTime latestLastUpdateTime)
	{
		UserProfileChangeQuery userProfileChangeQuery = new UserProfileChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		userProfileChangeQuery.Anniversary = true;
		userProfileChangeQuery.SingleValueProperty = true;
		userProfileChangeQuery.WebLog = true;
		userProfileChangeQuery.MultiValueProperty = true;
		userProfileChangeQuery.UpdateMetadata = false;
		if (actManager.TenantSiteHostCompatibilityLevel15OrGreater)
		{
			userProfileChangeQuery.Colleague = false;
			userProfileChangeQuery.DistributionListMembership = false;
			userProfileChangeQuery.SiteMembership = false;
			userProfileChangeQuery.Custom = false;
		}
		else
		{
			userProfileChangeQuery.Colleague = true;
			userProfileChangeQuery.DistributionListMembership = true;
			userProfileChangeQuery.SiteMembership = true;
			userProfileChangeQuery.Custom = true;
		}
		userProfileChangeQuery.ChangeTokenStart.ProfileType = ProfileType.User;
		userProfileChangeQuery.ChangeTokenStart.ChangeTime = latestLastUpdateTime;
		userProfileChangeQuery.ChangeTokenStart.EventId = latestLastEventId;
		return userProfileChangeQuery;
	}

	internal static bool GetUserEventsIDRange(ActivityManager am, DateTime previousRunTime, DateTime currentRunTime, out long minEventID, out long maxEventID)
	{
		minEventID = -1L;
		maxEventID = -1L;
		if (am == null)
		{
			throw new ArgumentNullException("am");
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = am.m_UPAProxy.GetProfileDatabaseSqlSession(am.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetUserEventsIDRange");
		sqlCommand.Parameters.Add("@partitionId", SqlDbType.UniqueIdentifier).Value = am.PartitionID;
		sqlCommand.Parameters.Add("@previousRunTime", SqlDbType.DateTime).Value = previousRunTime;
		sqlCommand.Parameters.Add("@currentRunTime", SqlDbType.DateTime).Value = currentRunTime;
		sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		try
		{
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader != null && sqlDataReader.HasRows && sqlDataReader.Read())
			{
				object obj = sqlDataReader[0];
				if (obj != null && obj != DBNull.Value)
				{
					minEventID = (long)obj;
				}
			}
			if (sqlDataReader != null && sqlDataReader.NextResult() && sqlDataReader.Read())
			{
				object obj2 = sqlDataReader[0];
				if (obj2 != null && obj2 != DBNull.Value)
				{
					maxEventID = (long)obj2;
				}
			}
			if (minEventID == -1 || maxEventID == -1)
			{
				return false;
			}
			return true;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1698183281u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererBase.GetUserEventsIDRange, Exception: {0} : {1}", sqlCommand.Parameters["@CorrelationId"].Value.ToString(), ex);
			return false;
		}
	}

	internal void ExecuteActivityFeedJob(DateTime previousRunTime)
	{
		UserProfileChangeCollection userProfileChangeCollection = null;
		long num = 0L;
		UserProfileChangeQuery userProfileChangeQuery = null;
		bool flag = false;
		checked
		{
			try
			{
				if (!GetUserEventsIDRange(m_objManager, previousRunTime, m_GathererRunTime, out var minEventID, out var maxEventID))
				{
					ULS.SendTraceTag(1698183282u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ActivityGathererProfile.ExecuteActivityFeedJob: MinEventID={0}, MaxEventID={1}, PreviousRun={2}, CurrentRun={3}", minEventID, maxEventID, previousRunTime, m_GathererRunTime);
					return;
				}
				long num2 = minEventID - 1;
				long num3 = num2;
				while (num2 < maxEventID)
				{
					try
					{
						userProfileChangeQuery = CreateUserProfileQuery(m_objManager, num2, previousRunTime);
						userProfileChangeCollection = ProfileBase.GetChanges(m_objManager.UserProfileManager, UserProfile.AllViewerRights, userProfileChangeQuery);
						num3 = ((userProfileChangeCollection.Count != 0) ? userProfileChangeCollection.ChangeToken.EventId : (num2 + m_objManager.MaxEventsPerBatch));
						int num4 = 0;
						int numChangesProcessed = 0;
						int totalEventsPublished = 0;
						int totalEventsConsolidated = 0;
						while (num4 < userProfileChangeCollection.Count)
						{
							ReInitialize();
							GenerateActivityEvents(userProfileChangeCollection, num4, out numChangesProcessed, out totalEventsPublished, out totalEventsConsolidated);
							ULS.SendTraceTag(1698183283u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ActivityGathererProfile.GenerateActivityEvents: Published " + totalEventsPublished.ToString(CultureInfo.InvariantCulture.NumberFormat) + ", Consolidated " + totalEventsConsolidated.ToString(CultureInfo.InvariantCulture.NumberFormat));
							num4 += numChangesProcessed;
							num += totalEventsPublished + totalEventsConsolidated;
						}
						if (num >= m_objManager.MaxEventsPerFeedJobRun)
						{
							break;
						}
					}
					catch (ChangeTokenTooEarlyException ex)
					{
						if (!flag)
						{
							flag = true;
							num3 = ex.FirstValidChangeNumber;
							continue;
						}
						ULS.SendTraceTag(1731226977u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.ExecuteActivityFeedJob: Data Base Access, Exception: {0} : {1}", m_objManager.PartitionID.ToString(), ex);
						num3 = num2 + m_objManager.MaxEventsPerBatch;
					}
					catch (Exception ex2)
					{
						ULS.SendTraceTag(1698183284u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.ExecuteActivityFeedJob: Data Base Access, Exception: {0} : {1}", m_objManager.PartitionID.ToString(), ex2);
						num3 = num2 + m_objManager.MaxEventsPerBatch;
					}
					finally
					{
						num2 = num3;
					}
				}
				if (num <= 0 && maxEventID - minEventID > 0 && !m_objManager.TenantSiteHostCompatibilityLevel15OrGreater)
				{
					CreateChangeMarkerEvent();
				}
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(1698183285u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.ExecuteActivityFeedJob: Data Base Access, Exception: {0} : {1}", m_objManager.PartitionID.ToString(), ex3);
			}
		}
	}

	internal void CreateChangeMarkerEvent()
	{
		ActivityType activityType = m_objManager.ActivityTypes["INTERNAL_ChangeMarker"];
		MinimalPerson minimalPerson = new MinimalPerson(m_objManager.PartitionID, m_objManager.CurrentUserId, m_objManager.CurrentUserEmail, m_objManager.CultureName, m_objManager.CurrentUserEmail, null);
		ActivityTemplateVariable activityTemplateVariable = new ActivityTemplateVariable();
		activityTemplateVariable.PublishDate = m_GathererRunTime;
		activityTemplateVariable.Publisher = minimalPerson.CreateEntity(m_objManager);
		activityTemplateVariable.Owner = minimalPerson.CreateEntity(m_objManager);
		activityTemplateVariable.Name = "Change Marker";
		activityTemplateVariable.Value = string.Empty;
		ActivityEvent activityEvent = new ActivityEvent(m_objManager, activityType.ActivityTypeId, "user", -1L, isPublished: false);
		activityEvent.LastUpdateTime = activityTemplateVariable.PublishDate;
		activityEvent.ATV = activityTemplateVariable;
		activityEvent.ItemPrivacy = 16;
		activityEvent.Commit();
	}

	private void GenerateActivityEvents(UserProfileChangeCollection changeCollPublished, int startIndex, out int numChangesProcessed, out int totalEventsPublished, out int totalEventsConsolidated)
	{
		numChangesProcessed = 0;
		totalEventsPublished = 0;
		totalEventsConsolidated = 0;
		try
		{
			ActivityFeedGatherer.GetUsersColleaguesAndRights(m_objManager, changeCollPublished, startIndex, out m_ownersOfProfileChanges, out m_colleaguesOfOwnersOfProfileChanges, out numChangesProcessed);
			m_eventsToTryToMulticast = new List<ActivityEvent>();
			GenerateActivityEventsToPublishAndMulticast(changeCollPublished, startIndex, numChangesProcessed);
			FinalizeAndCollectActivityEventsToPublish(out var eventsPublished);
			for (int i = 0; i < checked(eventsPublished.Count + m_objManager.MaxBatchSizeWrite - 1) / m_objManager.MaxBatchSizeWrite; i = checked(i + 1))
			{
				int num = m_objManager.MaxBatchSizeWrite;
				checked
				{
					if ((i + 1) * m_objManager.MaxBatchSizeWrite > eventsPublished.Count)
					{
						num = eventsPublished.Count - i * m_objManager.MaxBatchSizeWrite;
					}
					try
					{
						ActivityFeedGatherer.BatchWriteActivityEvents(eventsPublished, i * m_objManager.MaxBatchSizeWrite, num);
						totalEventsPublished += num;
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1698183286u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.GenerateActivityEvents: Published Events Batch Write, Exception: {0} : {1}", i.ToString(CultureInfo.InvariantCulture.NumberFormat), ex);
					}
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1698183287u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.GenerateActivityEvents: Published Events Generation, Exception: {0} : {1}", m_objManager.PartitionID, ex2);
		}
		try
		{
			ActivityFeedGatherer.MulticastActivityEvents(m_objManager, m_eventsToTryToMulticast, m_colleaguesOfOwnersOfProfileChanges, out m_eventsConsolidatedPerOwner);
			ActivityFeedGatherer.CollectActivityEventsToConsolidate(m_eventsConsolidatedPerOwner, out var eventsConsolidated);
			for (int j = 0; j < checked(eventsConsolidated.Count + m_objManager.MaxBatchSizeWrite - 1) / m_objManager.MaxBatchSizeWrite; j = checked(j + 1))
			{
				int num2 = m_objManager.MaxBatchSizeWrite;
				checked
				{
					if ((j + 1) * m_objManager.MaxBatchSizeWrite > eventsConsolidated.Count)
					{
						num2 = eventsConsolidated.Count - j * m_objManager.MaxBatchSizeWrite;
					}
					try
					{
						ActivityFeedGatherer.BatchWriteActivityEvents(eventsConsolidated, j * m_objManager.MaxBatchSizeWrite, num2);
						totalEventsConsolidated += num2;
					}
					catch (Exception ex3)
					{
						ULS.SendTraceTag(1698183288u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.BatchWriteActivityEventsConsolidated, Exception: {0} : {1}", j.ToString(CultureInfo.InvariantCulture.NumberFormat), ex3);
					}
				}
			}
		}
		catch (Exception ex4)
		{
			ULS.SendTraceTag(1698183289u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.GenerateActivityEventsConsolidated, Exception: {0} : {1}", m_objManager.PartitionID, ex4);
		}
		SPReliabilityMonitorBase.WriteStartTag(6586753u, "changesProcessedByTimerJob", null, default(Guid), SPLogType.Diagnostic, new Dictionary<string, object>
		{
			{ "ownersOfProfileChanges", m_ownersOfProfileChanges },
			{ "colleaguesOfOwnersOfProfileChanges", m_colleaguesOfOwnersOfProfileChanges },
			{ "numChangesProcessed", numChangesProcessed },
			{ "totalEventsPublished", totalEventsPublished },
			{ "totalEventsConsolidated", totalEventsConsolidated }
		});
	}

	private void GenerateActivityEventsToPublishAndMulticast(UserProfileChangeCollection changeCollPublished, int startIndex, int numChangesProcessed)
	{
		checked
		{
			for (int i = startIndex; i < startIndex + numChangesProcessed; i++)
			{
				try
				{
					ProfileBaseChange profileBaseChange = changeCollPublished[i];
					ActivityEvent activityEvent = null;
					switch (profileBaseChange.ObjectType)
					{
					case ObjectTypes.Anniversary:
					{
						UserProfileAnniversaryChange change4 = (UserProfileAnniversaryChange)profileBaseChange;
						activityEvent = GenerateActivityEventForAnniversary(change4);
						break;
					}
					case ObjectTypes.SingleValueProperty:
					{
						UserProfileSingleValueChange change3 = (UserProfileSingleValueChange)profileBaseChange;
						activityEvent = GenerateActivityEventForSingleValueProperty(change3);
						break;
					}
					case ObjectTypes.MultiValueProperty:
					{
						UserProfileMultiValueChange change2 = (UserProfileMultiValueChange)profileBaseChange;
						activityEvent = GenerateActivityEventForMultiValueProperty(change2);
						break;
					}
					case ObjectTypes.Colleague:
					{
						UserProfileColleagueChange changeColl = (UserProfileColleagueChange)profileBaseChange;
						activityEvent = GenerateActivityEventForColleagueAndMembership(changeColl, null);
						break;
					}
					case ObjectTypes.DLMembership:
					case ObjectTypes.SiteMembership:
					{
						UserProfileMembershipChange changeMember = (UserProfileMembershipChange)profileBaseChange;
						activityEvent = GenerateActivityEventForColleagueAndMembership(null, changeMember);
						break;
					}
					case ObjectTypes.WebLog:
					{
						UserProfileWebLogChange change = (UserProfileWebLogChange)profileBaseChange;
						activityEvent = GenerateActivityEventForWebLog(change);
						break;
					}
					}
					if (activityEvent != null)
					{
						m_eventsToTryToMulticast.Add(activityEvent);
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1698183290u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.GenerateActivityEventsToPublishAndMulticast, Exception: {0} : {1}", i.ToString(CultureInfo.InvariantCulture.NumberFormat), ex);
				}
			}
		}
	}

	private void FinalizeAndCollectActivityEventsToPublish(out List<ActivityEvent> eventsPublished)
	{
		eventsPublished = new List<ActivityEvent>();
		Dictionary<long, Dictionary<string, Microsoft.Office.Server.ActivityFeed.DeDupeList>>.Enumerator enumerator = m_eventsPublished.EventsPerOwnerPerType.GetEnumerator();
		while (enumerator.MoveNext())
		{
			Dictionary<string, Microsoft.Office.Server.ActivityFeed.DeDupeList>.Enumerator enumerator2 = enumerator.Current.Value.GetEnumerator();
			while (enumerator2.MoveNext())
			{
				if (enumerator2.Current.Value == null)
				{
					continue;
				}
				List<ActivityEvent> eventList = enumerator2.Current.Value.EventList;
				if (eventList == null || eventList.Count <= 0)
				{
					continue;
				}
				for (int i = 0; i < eventList.Count; i = checked(i + 1))
				{
					try
					{
						eventList[i].SaveATV();
						eventsPublished.Add(eventList[i]);
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1698183472u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.MergeDictionariesActivityEventsPublished, Exception: {0} : {1}", i.ToString(CultureInfo.InvariantCulture.NumberFormat), ex);
					}
				}
			}
		}
	}

	private ActivityEvent GenerateActivityEventForWebLog(UserProfileWebLogChange change)
	{
		if (change == null)
		{
			throw new ArgumentNullException("change");
		}
		if (change.ChangeType == ChangeTypes.Delete)
		{
			return null;
		}
		ActivityType activityType = null;
		ActivityEvent activityEvent = null;
		MinimalPerson value = null;
		bool flag = false;
		if (!m_ownersOfProfileChanges.TryGetValue(change.RecordId, out value) || value == null)
		{
			ULS.SendTraceTag(1698183474u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.GenerateActivityEventForMultiValueProperty, RecordId not found for user {0}.", change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat));
			return null;
		}
		string changeKey = change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat) + change.Title;
		activityEvent = m_eventsPublished.Get(change.RecordId, "BlogUpdate", changeKey, null, null);
		if (activityEvent != null && activityEvent.ItemPrivacy == change.ItemSecurity)
		{
			if (activityEvent.LastUpdateTime.CompareTo(change.EventTime) >= 0)
			{
				return null;
			}
			m_eventsPublished.Remove(activityEvent.EntityId, "BlogUpdate", changeKey, null, null);
			activityEvent.Dispose();
			activityEvent = null;
			flag = true;
		}
		if (change.ChangeType == ChangeTypes.Modify && !flag)
		{
			return null;
		}
		activityType = m_objManager.ActivityTypes["BlogUpdate"];
		if (m_objManager.TenantSiteHostCompatibilityLevel15OrGreater)
		{
			try
			{
				SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem = new SPSocialPostDefinitionDataItem();
				sPSocialPostDefinitionDataItem.PlaceholderName = "{Blog}";
				sPSocialPostDefinitionDataItem.ItemType = SPSocialPostDefinitionDataItemType.Link;
				sPSocialPostDefinitionDataItem.Uri = new Uri(change.PermaLink);
				sPSocialPostDefinitionDataItem.Text = change.Title;
				SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem2 = sPSocialPostDefinitionDataItem;
				SPSocialPostDefinitionData sPSocialPostDefinitionData = new SPSocialPostDefinitionData();
				sPSocialPostDefinitionData.Name = "Microsoft.SharePoint.Microfeed.NewBlogPost";
				sPSocialPostDefinitionData.Items = new SPSocialPostDefinitionDataItem[1] { sPSocialPostDefinitionDataItem2 };
				SPSocialPostDefinitionData postDefinitionData = sPSocialPostDefinitionData;
				m_objManager.AddActivityEventToUsersSocialFeedPosts(change.AccountName, postDefinitionData);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1372818u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.GenerateActivityEventForWebLog (Creating Social Feed Event), \r\n                                     AccountName: {0}, Activity: {1}, Title: {2}, Link: {3}, Exception: {4}.", change.AccountName, activityType.ActivityTypeDisplayName, change.Title, change.PermaLink, ex.Message);
			}
			return null;
		}
		ActivityTemplateVariable activityTemplateVariable = new ActivityTemplateVariable();
		activityTemplateVariable.PublishDate = change.EventTime;
		activityTemplateVariable.Publisher = value.CreateEntity(m_objManager);
		activityTemplateVariable.Owner = value.CreateEntity(m_objManager);
		activityTemplateVariable.Link = Link.CreateLink(change.PermaLink, change.Title, null, null);
		activityTemplateVariable.Name = change.Title;
		activityTemplateVariable.Value = change.PermaLink;
		activityEvent = new ActivityEvent(m_objManager, activityType.ActivityTypeId, "user", change.RecordId, isPublished: true);
		activityEvent.LastUpdateTime = activityTemplateVariable.PublishDate;
		activityEvent.ATV = activityTemplateVariable;
		activityEvent.ItemPrivacy = change.ItemSecurity;
		m_eventsPublished.Add(activityEvent, activityType.ActivityTypeName, changeKey, null, null);
		return activityEvent;
	}

	private ActivityEvent GenerateActivityEventForAnniversary(UserProfileAnniversaryChange change)
	{
		if (change == null)
		{
			throw new ArgumentNullException("change");
		}
		if (change.ProfileProperty == null)
		{
			ULS.SendTraceTag(1698183475u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.GenerateActivityEventForAnniversary, ProfileProperty not found for user {0}.", change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat));
			return null;
		}
		ActivityType activityType = null;
		ActivityEvent activityEvent = null;
		MinimalPerson value = null;
		if (!m_ownersOfProfileChanges.TryGetValue(change.RecordId, out value) || value == null)
		{
			ULS.SendTraceTag(1698183476u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.GenerateActivityEventForAnniversary, RecordId not found for user {0}.", change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat));
			return null;
		}
		DateTime anniversary = change.Anniversary;
		int days = anniversary.Subtract(DateTime.UtcNow.Date).Days;
		int num = 0;
		if (m_objManager.TenantSiteHostCompatibilityLevel15OrGreater)
		{
			if (days != 0)
			{
				return null;
			}
		}
		else if (days != 0 && days != 3)
		{
			return null;
		}
		if (string.Compare(change.ProfileProperty.Name, "SPS-Birthday", StringComparison.OrdinalIgnoreCase) == 0)
		{
			if (days == 0)
			{
				activityType = m_objManager.ActivityTypes["Birthday_Today"];
				activityEvent = m_eventsPublished.Get(change.RecordId, "Birthday_Today", change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat), null, null);
				if (activityEvent != null && activityEvent.ItemPrivacy == change.ItemSecurity)
				{
					m_eventsPublished.Remove(change.RecordId, "Birthday_Reminder", change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat), null, null);
				}
			}
			else
			{
				activityType = m_objManager.ActivityTypes["Birthday_Reminder"];
				activityEvent = m_eventsPublished.Get(change.RecordId, "Birthday_Today", change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat), null, null);
				if (activityEvent != null)
				{
					return null;
				}
				activityEvent = m_eventsPublished.Get(change.RecordId, "Birthday_Reminder", change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat), null, null);
				if (activityEvent != null)
				{
					return null;
				}
			}
		}
		else
		{
			if (string.Compare(change.ProfileProperty.Name, "SPS-HireDate", StringComparison.OrdinalIgnoreCase) != 0)
			{
				return null;
			}
			UserProfile userProfile = m_objManager.UserProfileManager.GetUserProfile(change.RecordId, doNotResolveToMasterAccount: false, loadFullProfile: true);
			DateTime dateTime = (DateTime)userProfile["SPS-HireDate"].Value;
			num = checked(DateTime.Today.AddDays(days).Year - dateTime.Date.Year);
			if (num == 0)
			{
				throw new UserProfileException("Invalid anniversary event");
			}
			if (days == 0)
			{
				activityType = m_objManager.ActivityTypes["WorkplaceAnniversary_Today"];
				activityEvent = m_eventsPublished.Get(change.RecordId, "WorkplaceAnniversary_Today", change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat), null, null);
				if (activityEvent != null && activityEvent.ItemPrivacy == change.ItemSecurity)
				{
					m_eventsPublished.Remove(change.RecordId, "WorkplaceAnniversary_Reminder", change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat), null, null);
				}
			}
			else
			{
				activityType = m_objManager.ActivityTypes["WorkplaceAnniversary_Reminder"];
				activityEvent = m_eventsPublished.Get(change.RecordId, "WorkplaceAnniversary_Today", change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat), null, null);
				if (activityEvent != null)
				{
					return null;
				}
				activityEvent = m_eventsPublished.Get(change.RecordId, "WorkplaceAnniversary_Reminder", change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat), null, null);
				if (activityEvent != null)
				{
					return null;
				}
			}
		}
		if (m_objManager.TenantSiteHostCompatibilityLevel15OrGreater)
		{
			try
			{
				if (activityType == m_objManager.ActivityTypes["Birthday_Today"])
				{
					SPSocialPostDefinitionData sPSocialPostDefinitionData = new SPSocialPostDefinitionData();
					sPSocialPostDefinitionData.Name = "Microsoft.SharePoint.Microfeed.BirthdayPost";
					SPSocialPostDefinitionData postDefinitionData = sPSocialPostDefinitionData;
					m_objManager.AddActivityEventToUsersSocialFeedPosts(change.AccountName, postDefinitionData);
				}
				else if (activityType == m_objManager.ActivityTypes["WorkplaceAnniversary_Today"])
				{
					SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem = new SPSocialPostDefinitionDataItem();
					sPSocialPostDefinitionDataItem.PlaceholderName = "{NumberOfYears}";
					sPSocialPostDefinitionDataItem.ItemType = SPSocialPostDefinitionDataItemType.Text;
					sPSocialPostDefinitionDataItem.Text = num.ToString(CultureInfo.CurrentCulture);
					SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem2 = sPSocialPostDefinitionDataItem;
					SPSocialPostDefinitionData sPSocialPostDefinitionData2 = new SPSocialPostDefinitionData();
					sPSocialPostDefinitionData2.Name = "Microsoft.SharePoint.Microfeed.WorkplaceAnniversaryPost";
					sPSocialPostDefinitionData2.Items = new SPSocialPostDefinitionDataItem[1] { sPSocialPostDefinitionDataItem2 };
					SPSocialPostDefinitionData postDefinitionData2 = sPSocialPostDefinitionData2;
					m_objManager.AddActivityEventToUsersSocialFeedPosts(change.AccountName, postDefinitionData2);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1372819u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.GenerateActivityEventForMultiValueProperty (Creating Social Feed Event), \r\n                                     AccountName: {0}, Activity: {1}, DisplayName: {2}, Exception: {3}.", change.AccountName, activityType.ActivityTypeDisplayName, change.ProfileProperty.DisplayName, ex.Message);
			}
			return null;
		}
		ActivityTemplateVariable activityTemplateVariable = new ActivityTemplateVariable();
		activityTemplateVariable.DateOnly = anniversary;
		activityTemplateVariable.DateOnlySpecified = true;
		activityTemplateVariable.PublishDate = change.EventTime;
		activityTemplateVariable.Publisher = value.CreateEntity(m_objManager);
		activityTemplateVariable.Owner = value.CreateEntity(m_objManager);
		activityTemplateVariable.Name = anniversary.ToLongDateString();
		if (num > 0)
		{
			activityTemplateVariable.Value = num.ToString(CultureInfo.CurrentCulture);
		}
		activityEvent = new ActivityEvent(m_objManager, activityType.ActivityTypeId, "user", change.RecordId, isPublished: true);
		activityEvent.LastUpdateTime = activityTemplateVariable.PublishDate;
		activityEvent.ATV = activityTemplateVariable;
		activityEvent.ItemPrivacy = change.ItemSecurity;
		m_eventsPublished.Add(activityEvent, activityType.ActivityTypeName, activityEvent.EntityId.ToString(CultureInfo.InvariantCulture.NumberFormat), null, null);
		return activityEvent;
	}

	private ActivityEvent GenerateActivityEventForSingleValueProperty(UserProfileSingleValueChange change)
	{
		if (change == null)
		{
			throw new ArgumentNullException("change");
		}
		if (!change.ProfileProperty.IsColleagueEventLog)
		{
			return null;
		}
		ActivityType activityType = null;
		ActivityEvent activityEvent = null;
		MinimalPerson value = null;
		if (!m_ownersOfProfileChanges.TryGetValue(change.RecordId, out value) || value == null)
		{
			ULS.SendTraceTag(1698183477u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.GenerateActivityEventForSingleValueProperty, RecordId not found for user {0}.", change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat));
			return null;
		}
		string changeKey = change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat) + change.ProfileProperty.Name + change.ItemSecurity.ToString(CultureInfo.InvariantCulture.NumberFormat);
		string addKey = change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat) + " All Singles" + change.ItemSecurity.ToString(CultureInfo.InvariantCulture.NumberFormat);
		string text = null;
		activityType = ((string.Compare(change.ProfileProperty.Name, "Manager", StringComparison.OrdinalIgnoreCase) == 0) ? m_objManager.ActivityTypes["ManagerChange"] : ((string.Compare(change.ProfileProperty.Name, "Title", StringComparison.OrdinalIgnoreCase) == 0) ? m_objManager.ActivityTypes["TitleChange"] : ((string.Compare(change.ProfileProperty.Name, "SPS-StatusNotes", StringComparison.OrdinalIgnoreCase) != 0) ? m_objManager.ActivityTypes["ProfilePropertyChange"] : m_objManager.ActivityTypes["StatusMessage"])));
		if (m_objManager.TenantSiteHostCompatibilityLevel15OrGreater && activityType != m_objManager.ActivityTypes["TitleChange"])
		{
			return null;
		}
		checked
		{
			if (activityType.ActivityTypeName != "ProfilePropertyChange")
			{
				activityEvent = m_eventsPublished.Get(change.RecordId, activityType.ActivityTypeName, changeKey, null, null);
				if (activityEvent != null && activityEvent.ItemPrivacy == change.ItemSecurity)
				{
					if (activityEvent.LastUpdateTime.CompareTo(change.EventTime) >= 0)
					{
						return null;
					}
					m_eventsPublished.Remove(activityEvent.EntityId, activityType.ActivityTypeName, changeKey, addKey, null);
					activityEvent.Dispose();
					activityEvent = null;
				}
			}
			else
			{
				if (change.NewValue != null)
				{
					switch (change.ProfileProperty.Type)
					{
					case "timezone":
					{
						int num = (int)change.NewValue;
						text = num.ToString(CultureInfo.InvariantCulture);
						foreach (SPTimeZone globalTimeZone in SPRegionalSettings.GlobalTimeZones)
						{
							if (globalTimeZone.ID == num)
							{
								text = globalTimeZone.Description;
								break;
							}
						}
						break;
					}
					case "date":
					{
						using (SPSite sPSite = m_objManager.GetMySiteHost())
						{
							DateTime date = (DateTime)change.NewValue;
							if (sPSite == null || sPSite.RootWeb == null)
							{
								text = date.ToString(CultureInfo.CurrentUICulture.DateTimeFormat.ShortDatePattern, CultureInfo.CurrentUICulture);
								break;
							}
							DateTime date2 = sPSite.RootWeb.RegionalSettings.TimeZone.LocalTimeToUTC(date);
							text = SPUtility.FormatDate(sPSite.RootWeb, date2, SPDateFormat.DateOnly);
						}
						break;
					}
					case "datenoyear":
					{
						using (SPSite sPSite3 = m_objManager.GetMySiteHost())
						{
							DateTime date4 = (DateTime)change.NewValue;
							if (sPSite3 == null || sPSite3.RootWeb == null)
							{
								text = date4.ToString(CultureInfo.CurrentUICulture.DateTimeFormat.MonthDayPattern, CultureInfo.CurrentUICulture);
								break;
							}
							DateTime date5 = sPSite3.RootWeb.RegionalSettings.TimeZone.LocalTimeToUTC(date4);
							text = SPUtility.FormatDate(sPSite3.RootWeb, date5, SPDateFormat.MonthDayOnly);
						}
						break;
					}
					case "date time":
					{
						using (SPSite sPSite2 = m_objManager.GetMySiteHost())
						{
							DateTime date3 = (DateTime)change.NewValue;
							text = ((sPSite2 != null && sPSite2.RootWeb != null) ? SPUtility.FormatDate(sPSite2.RootWeb, date3, SPDateFormat.DateTime) : date3.ToString(CultureInfo.CurrentUICulture));
						}
						break;
					}
					default:
					{
						text = Microsoft.Office.Server.ActivityFeed.Utilities.CropLongString(change.NewValue.ToString(), 200);
						PropertyDataType propertyDataType = change.ProfileProperty.DataTypes[change.ProfileProperty.Type];
						if (propertyDataType != null && propertyDataType.IsHTML)
						{
							text = SafeHtmlWrapper.StripHtmlToPlainText(text, includingNbsp: true, includingNCR: true);
						}
						break;
					}
					}
				}
				activityEvent = m_eventsPublished.Get(change.RecordId, activityType.ActivityTypeName, null, addKey, null);
				if (activityEvent != null && activityEvent.ItemPrivacy == change.ItemSecurity)
				{
					bool flag = false;
					if (activityEvent.LinksList == null || activityEvent.LinksList.Count == 0)
					{
						if (activityEvent.ATV.Name == change.ProfileProperty.DisplayName)
						{
							flag = true;
						}
					}
					else
					{
						for (int num2 = activityEvent.LinksList.Count - 1; num2 >= 0; num2--)
						{
							if (activityEvent.LinksList[num2] != null && activityEvent.LinksList[num2].Name == change.ProfileProperty.DisplayName)
							{
								activityEvent.LinksList.RemoveAt(num2);
							}
						}
						if (activityEvent.LinksList.Count == 0)
						{
							flag = true;
						}
					}
					if (flag)
					{
						m_eventsPublished.Remove(change.RecordId, activityType.ActivityTypeName, changeKey, addKey, null);
						activityEvent.Dispose();
						activityEvent = null;
					}
				}
				if (change.ChangeType == ChangeTypes.Delete)
				{
					return null;
				}
				if (activityEvent != null && activityEvent.ItemPrivacy == change.ItemSecurity)
				{
					if (activityEvent.LinksList == null || activityEvent.LinksList.Count == 0)
					{
						ActivityTemplateVariable aTV = activityEvent.ATV;
						activityEvent.LinksList.Add(Link.CreateLink(null, aTV.Name, null, aTV.Value));
						if (change.EventTime.CompareTo(activityEvent.LastUpdateTime) > 0)
						{
							activityEvent.LastUpdateTime = change.EventTime;
						}
						aTV.Name = null;
						aTV.Value = null;
						activityEvent.ATV = aTV;
					}
					if (activityEvent.LinksList.Count >= m_objManager.MaxRollupSize)
					{
						return null;
					}
					activityEvent.LinksList.Add(Link.CreateLink(null, change.ProfileProperty.DisplayName, null, text));
					if (change.EventTime.CompareTo(activityEvent.LastUpdateTime) > 0)
					{
						activityEvent.LastUpdateTime = change.EventTime;
					}
					return null;
				}
			}
			if (change.ChangeType == ChangeTypes.Delete)
			{
				return null;
			}
			if (m_objManager.TenantSiteHostCompatibilityLevel15OrGreater)
			{
				try
				{
					if (activityType == m_objManager.ActivityTypes["TitleChange"])
					{
						string text2 = string.Empty;
						if (!string.IsNullOrWhiteSpace(text))
						{
							text2 = text;
						}
						else if (change.NewValue != null)
						{
							text2 = change.NewValue.ToString();
						}
						SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem = new SPSocialPostDefinitionDataItem();
						sPSocialPostDefinitionDataItem.PlaceholderName = "{Title}";
						sPSocialPostDefinitionDataItem.ItemType = SPSocialPostDefinitionDataItemType.Text;
						sPSocialPostDefinitionDataItem.Text = text2;
						SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem2 = sPSocialPostDefinitionDataItem;
						SPSocialPostDefinitionData sPSocialPostDefinitionData = new SPSocialPostDefinitionData();
						sPSocialPostDefinitionData.Name = "Microsoft.SharePoint.Microfeed.JobTitleChangePost";
						sPSocialPostDefinitionData.Items = new SPSocialPostDefinitionDataItem[1] { sPSocialPostDefinitionDataItem2 };
						SPSocialPostDefinitionData postDefinitionData = sPSocialPostDefinitionData;
						m_objManager.AddActivityEventToUsersSocialFeedPosts(change.AccountName, postDefinitionData);
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1372820u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.GenerateActivityEventForSingleValueProperty (Creating Social Feed Event), \r\n                                     AccountName: {0}, Activity: {1}, DisplayName: {2}, Exception: {3}.", change.AccountName, activityType.ActivityTypeDisplayName, change.ProfileProperty.DisplayName, ex.Message);
				}
				return null;
			}
			ActivityTemplateVariable activityTemplateVariable = new ActivityTemplateVariable();
			activityTemplateVariable.PublishDate = change.EventTime;
			activityTemplateVariable.Publisher = value.CreateEntity(m_objManager);
			activityTemplateVariable.Owner = value.CreateEntity(m_objManager);
			activityTemplateVariable.Name = change.ProfileProperty.DisplayName;
			if (text != null)
			{
				activityTemplateVariable.Value = text;
			}
			else if (change.NewValue != null)
			{
				activityTemplateVariable.Value = change.NewValue.ToString();
			}
			if (activityType.ActivityTypeName == "ManagerChange")
			{
				UserProfile newValueProfile = change.NewValueProfile;
				if (newValueProfile != null)
				{
					activityTemplateVariable.Link = Link.CreateLink(newValueProfile.PublicUrl.AbsoluteUri, newValueProfile.DisplayName, null, null);
				}
				else
				{
					activityTemplateVariable.Link = Link.CreateLink(null, activityTemplateVariable.Value, null, null);
				}
			}
			activityEvent = new ActivityEvent(m_objManager, activityType.ActivityTypeId, "user", change.RecordId, isPublished: true);
			activityEvent.LastUpdateTime = activityTemplateVariable.PublishDate;
			activityEvent.ATV = activityTemplateVariable;
			activityEvent.ItemPrivacy = change.ItemSecurity;
			m_eventsPublished.Add(activityEvent, activityType.ActivityTypeName, changeKey, addKey, null);
			return activityEvent;
		}
	}

	private ActivityEvent GenerateActivityEventForMultiValueProperty(UserProfileMultiValueChange change)
	{
		if (change == null)
		{
			throw new ArgumentNullException("change");
		}
		if (change != null && !change.ProfileProperty.IsColleagueEventLog)
		{
			return null;
		}
		if (change.ChangeType == ChangeTypes.Delete)
		{
			return null;
		}
		ActivityType activityType = null;
		ActivityEvent activityEvent = null;
		MinimalPerson value = null;
		if (!m_ownersOfProfileChanges.TryGetValue(change.RecordId, out value) || value == null)
		{
			ULS.SendTraceTag(1698183478u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.GenerateActivityEventForMultiValueProperty, RecordId not found for user {0}.", change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat));
			return null;
		}
		string text = null;
		text = ((change.ChangeType == ChangeTypes.Delete) ? null : ((!change.ProfileProperty.IsTaxonomic) ? change.ChangedValue.ToString() : change.SecondaryValue));
		string addKey = change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat) + change.ProfileProperty.Name;
		string changeKey = string.Concat('{', change.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat), ',', change.ProfileProperty.Name, ',', change.ChangedValue, '}');
		activityEvent = m_eventsPublished.Get(change.RecordId, "ProfilePropertyChange", changeKey, null, null);
		if (activityEvent != null && activityEvent.ItemPrivacy == change.ItemSecurity)
		{
			if (activityEvent.LastUpdateTime.CompareTo(change.EventTime) < 0)
			{
				activityEvent.LastUpdateTime = change.EventTime;
			}
			return null;
		}
		activityEvent = m_eventsPublished.Get(change.RecordId, "ProfilePropertyChange", null, addKey, null);
		if (activityEvent != null && activityEvent.ItemPrivacy == change.ItemSecurity)
		{
			if (activityEvent.LinksList == null || activityEvent.LinksList.Count == 0)
			{
				activityEvent.Separator = StringResourceManager.GetString(LocStringId.ActivityFeedListItemSeparatorComma);
				ActivityTemplateVariable aTV = activityEvent.ATV;
				activityEvent.LinksList.Add(Link.CreateLink(null, aTV.Name, null, aTV.Value));
				if (change.EventTime.CompareTo(activityEvent.LastUpdateTime) > 0)
				{
					activityEvent.LastUpdateTime = change.EventTime;
				}
				aTV.Name = null;
				aTV.Value = null;
				activityEvent.ATV = aTV;
			}
			if (activityEvent.LinksList.Count >= m_objManager.MaxRollupSize)
			{
				return null;
			}
			activityEvent.LinksList.Add(Link.CreateLink(null, null, null, text));
			if (change.EventTime.CompareTo(activityEvent.LastUpdateTime) > 0)
			{
				activityEvent.LastUpdateTime = change.EventTime;
			}
			return null;
		}
		activityType = m_objManager.ActivityTypes["ProfilePropertyChange"];
		if (m_objManager.TenantSiteHostCompatibilityLevel15OrGreater)
		{
			if (change.ProfileProperty.Name == "SPS-Responsibility")
			{
				try
				{
					List<Guid?> taxonomyTermIds = change.ChangedProfile.GetProfileValueCollection("SPS-Responsibility").GetTaxonomyTermIds();
					Guid termGuid = Guid.NewGuid();
					if (taxonomyTermIds.Count > 0)
					{
						termGuid = taxonomyTermIds[0].Value;
					}
					SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem = new SPSocialPostDefinitionDataItem();
					sPSocialPostDefinitionDataItem.PlaceholderName = "{AskMeAbout}";
					sPSocialPostDefinitionDataItem.ItemType = SPSocialPostDefinitionDataItemType.Link;
					sPSocialPostDefinitionDataItem.Uri = GetAskMeAboutUrl(change.ProfileManager, change.AccountName, change.ChangedProfile.DisplayName, termGuid, text);
					sPSocialPostDefinitionDataItem.Text = text;
					SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem2 = sPSocialPostDefinitionDataItem;
					SPSocialPostDefinitionData sPSocialPostDefinitionData = new SPSocialPostDefinitionData();
					sPSocialPostDefinitionData.Name = "Microsoft.SharePoint.Microfeed.AskMeAboutPost";
					sPSocialPostDefinitionData.Items = new SPSocialPostDefinitionDataItem[1] { sPSocialPostDefinitionDataItem2 };
					SPSocialPostDefinitionData postDefinitionData = sPSocialPostDefinitionData;
					m_objManager.AddActivityEventToUsersSocialFeedPosts(change.AccountName, postDefinitionData);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1372821u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.GenerateActivityEventForMultiValueProperty (Creating Social Feed Event), \r\n                                         AccountName: {0}, Activity: {1}, DisplayName: {2}, Value: {3}, Exception: {4}.", change.AccountName, activityType.ActivityTypeDisplayName, change.ProfileProperty.DisplayName, text, ex.Message);
				}
			}
			else if (change.ProfileProperty.Name == "SPS-HashTags")
			{
				try
				{
					Guid tagGuid = (Guid)change.NewValueInternal;
					SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem3 = new SPSocialPostDefinitionDataItem();
					sPSocialPostDefinitionDataItem3.PlaceholderName = "{Tag}";
					sPSocialPostDefinitionDataItem3.ItemType = SPSocialPostDefinitionDataItemType.Tag;
					sPSocialPostDefinitionDataItem3.TagGuid = tagGuid;
					sPSocialPostDefinitionDataItem3.Text = text;
					SPSocialPostDefinitionDataItem sPSocialPostDefinitionDataItem4 = sPSocialPostDefinitionDataItem3;
					SPSocialPostDefinitionData sPSocialPostDefinitionData2 = new SPSocialPostDefinitionData();
					sPSocialPostDefinitionData2.Name = "Microsoft.SharePoint.Microfeed.TagFollowingPost";
					sPSocialPostDefinitionData2.Items = new SPSocialPostDefinitionDataItem[1] { sPSocialPostDefinitionDataItem4 };
					SPSocialPostDefinitionData postDefinitionData2 = sPSocialPostDefinitionData2;
					m_objManager.AddActivityEventToUsersSocialFeedPosts(change.AccountName, postDefinitionData2);
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1372822u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.GenerateActivityEventForMultiValueProperty (Creating Social Feed Event - Interest), \r\n                                         AccountName: {0}, Activity: {1}, DisplayName: {2}, Value: {3}, Exception: {4}.", change.AccountName, activityType.ActivityTypeDisplayName, change.ProfileProperty.DisplayName, text, ex2.Message);
				}
			}
			return null;
		}
		ActivityTemplateVariable activityTemplateVariable = new ActivityTemplateVariable();
		activityTemplateVariable.PublishDate = change.EventTime;
		activityTemplateVariable.Publisher = value.CreateEntity(m_objManager);
		activityTemplateVariable.Owner = value.CreateEntity(m_objManager);
		activityTemplateVariable.Name = change.ProfileProperty.DisplayName;
		if (change.ChangeType == ChangeTypes.Delete)
		{
			activityTemplateVariable.Value = string.Empty;
		}
		else if (text != null)
		{
			activityTemplateVariable.Value = text;
		}
		else
		{
			activityTemplateVariable.Value = null;
		}
		activityEvent = new ActivityEvent(m_objManager, activityType.ActivityTypeId, "user", change.RecordId, isPublished: true);
		activityEvent.LastUpdateTime = activityTemplateVariable.PublishDate;
		activityEvent.ATV = activityTemplateVariable;
		activityEvent.ItemPrivacy = change.ItemSecurity;
		m_eventsPublished.Add(activityEvent, activityType.ActivityTypeName, changeKey, addKey, null);
		return activityEvent;
	}

	private static Uri GetAskMeAboutUrl(ProfileManagerBase profileManager, string accountName, string displayName, Guid termGuid, string termName)
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = profileManager.UserProfileApplicationProxy;
		Guid partitionID = profileManager.PartitionID;
		string mySitePortalUrl = userProfileApplicationProxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, partitionID);
		string askMeAboutUrl = MBUtilities.GetAskMeAboutUrl(accountName, displayName, termGuid, termName, mySitePortalUrl);
		return new Uri(askMeAboutUrl);
	}

	private ActivityEvent GenerateActivityEventForColleagueAndMembership(UserProfileColleagueChange changeColl, UserProfileMembershipChange changeMember)
	{
		if (changeColl == null && changeMember == null)
		{
			throw new ArgumentNullException("changeColl");
		}
		if (changeColl != null && changeMember != null)
		{
			throw new ArgumentException();
		}
		string changeKey = null;
		long num = -1L;
		DateTime dateTime = m_GathererRunTime;
		int num2 = 1;
		string text = null;
		string href = null;
		if (changeColl != null)
		{
			if (changeColl.ChangeType != ChangeTypes.Add)
			{
				return null;
			}
			num = changeColl.RecordId;
		}
		if (changeMember != null)
		{
			if (changeMember.ChangeType != ChangeTypes.Add)
			{
				return null;
			}
			num = changeMember.RecordId;
		}
		string addKey = num.ToString(CultureInfo.InvariantCulture.NumberFormat);
		ActivityType activityType = null;
		ActivityEvent activityEvent = null;
		MinimalPerson value = null;
		if (!m_ownersOfProfileChanges.TryGetValue(num, out value) || value == null)
		{
			ULS.SendTraceTag(1698183479u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.GenerateActivityEventForColleaguesAndMembership, RecordId not found for user {0}.", num.ToString(CultureInfo.InvariantCulture.NumberFormat));
			return null;
		}
		ProfileBase profileBase = null;
		string text2 = null;
		if (changeColl != null)
		{
			num = changeColl.RecordId;
			dateTime = changeColl.EventTime;
			num2 = changeColl.ItemSecurity;
			activityType = m_objManager.ActivityTypes["ColleagueAddition"];
			changeKey = changeColl.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat) + ',' + changeColl.ColleagueRecordId.ToString(CultureInfo.InvariantCulture.NumberFormat);
			profileBase = changeColl.Colleague;
			text2 = changeColl.ColleagueAccountName;
		}
		else if (changeMember != null)
		{
			num = changeMember.RecordId;
			dateTime = changeMember.EventTime;
			num2 = changeMember.ItemSecurity;
			activityType = m_objManager.ActivityTypes["DLMembershipChange"];
			changeKey = changeMember.RecordId.ToString(CultureInfo.InvariantCulture.NumberFormat) + ',' + changeMember.MemberGroupId.ToString(CultureInfo.InvariantCulture.NumberFormat);
			profileBase = changeMember.MemberGroup;
		}
		if (profileBase != null)
		{
			if (profileBase.PublicUrl != null)
			{
				href = profileBase.PublicUrl.AbsoluteUri;
			}
			text = profileBase.DisplayName;
		}
		else
		{
			if (string.IsNullOrEmpty(text2))
			{
				ULS.SendTraceTag(1719021684u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ActivityGathererProfile.GenerateActivityEventForColleagueAndMembership, Unable to find the membergroup or colleague details. Skipping event id {0}.", changeColl?.Id ?? changeMember.Id);
				return null;
			}
			text = text2;
		}
		activityEvent = m_eventsPublished.Get(num, activityType.ActivityTypeName, changeKey, null, null);
		if (activityEvent != null && activityEvent.ItemPrivacy == num2)
		{
			if (activityEvent.LastUpdateTime.CompareTo(changeColl.EventTime) < 0)
			{
				activityEvent.LastUpdateTime = changeColl.EventTime;
			}
			return null;
		}
		activityEvent = m_eventsPublished.Get(num, activityType.ActivityTypeName, null, addKey, null);
		if (activityEvent != null && activityEvent.ItemPrivacy == num2)
		{
			if (activityEvent.LinksList == null || activityEvent.LinksList.Count == 0)
			{
				activityEvent.Separator = StringResourceManager.GetString(LocStringId.ActivityFeedListItemSeparatorComma);
				ActivityTemplateVariable aTV = activityEvent.ATV;
				activityEvent.LinksList.Add(aTV.Link);
				if (dateTime.CompareTo(activityEvent.LastUpdateTime) > 0)
				{
					activityEvent.LastUpdateTime = dateTime;
				}
				aTV.Name = null;
				aTV.Value = null;
				activityEvent.ATV = aTV;
			}
			if (activityEvent.LinksList.Count >= m_objManager.MaxRollupSize)
			{
				return null;
			}
			activityEvent.LinksList.Add(Link.CreateLink(href, text, null, null));
			if (dateTime.CompareTo(activityEvent.LastUpdateTime) > 0)
			{
				activityEvent.LastUpdateTime = dateTime;
			}
			return null;
		}
		ActivityTemplateVariable activityTemplateVariable = new ActivityTemplateVariable();
		activityTemplateVariable.PublishDate = dateTime;
		activityTemplateVariable.Publisher = value.CreateEntity(m_objManager);
		activityTemplateVariable.Owner = value.CreateEntity(m_objManager);
		activityTemplateVariable.Link = Link.CreateLink(href, text, null, null);
		activityTemplateVariable.Name = text;
		activityEvent = new ActivityEvent(m_objManager, activityType.ActivityTypeId, "user", num, isPublished: true);
		activityEvent.LastUpdateTime = activityTemplateVariable.PublishDate;
		activityEvent.ATV = activityTemplateVariable;
		activityEvent.ItemPrivacy = num2;
		m_eventsPublished.Add(activityEvent, activityType.ActivityTypeName, changeKey, num.ToString(CultureInfo.InvariantCulture), null);
		return activityEvent;
	}
}
