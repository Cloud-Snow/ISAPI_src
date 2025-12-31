using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Represents the base class for all activity feed gatherers.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ActivityFeedGatherer
{
	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_upaProxy;

	private Guid m_partitionId = Guid.Empty;

	private ActivityManager m_am;

	internal ActivityFeedGatherer(Microsoft.Office.Server.Administration.UserProfileApplication upa, Guid partitionId)
		: this(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(upa), partitionId)
	{
	}

	internal ActivityFeedGatherer(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy, Guid partitionId)
	{
		m_upaProxy = upaProxy;
		m_partitionId = partitionId;
	}

	internal ActivityFeedGatherer(Microsoft.Office.Server.Administration.UserProfileApplication upa)
		: this(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(upa), Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(SPServiceContext.Current))
	{
	}

	internal ActivityFeedGatherer(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy)
		: this(upaProxy, Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(SPServiceContext.Current))
	{
	}

	internal ActivityFeedGatherer()
		: this(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(SPServiceContext.Current), Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(SPServiceContext.Current))
	{
	}

	internal ActivityFeedGatherer(ActivityManager am)
		: this(am.UserProfileApplicationProxy, am.PartitionID)
	{
		m_am = am;
	}

	internal static void GetLatestLastUpdateTime(ActivityManager am, out DateTime latestLUTConsolidated, out DateTime latestLUTPublished)
	{
		latestLUTConsolidated = DateTime.UtcNow.Subtract(new TimeSpan(72000000000L));
		latestLUTPublished = latestLUTConsolidated;
		if (am == null)
		{
			throw new ArgumentNullException("am");
		}
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = false;
		for (int i = 0; i < 3; i = checked(i + 1))
		{
			ActivityApplication activityApplication = am.ActivityApplications[Microsoft.Office.Server.ActivityFeed.ActivityFeedApplications.ActivityFeed_ApplicationNames[i]];
			if (activityApplication != null)
			{
				if (flag)
				{
					stringBuilder.Append(";");
				}
				flag = true;
				stringBuilder.Append(activityApplication.ApplicationId.ToString(CultureInfo.InvariantCulture.NumberFormat));
			}
		}
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = am.m_UPAProxy.GetProfileDatabaseSqlSession(am.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "activityFeed_GetLatestLastUpdateTimeConsolidated");
			sqlCommand.Parameters.Add("@viewerPartitionId", SqlDbType.UniqueIdentifier).Value = am.PartitionID;
			sqlCommand.Parameters.Add("@applicationIDs", SqlDbType.NVarChar, 1000).Value = stringBuilder.ToString();
			sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				if (sqlDataReader.HasRows && sqlDataReader.Read())
				{
					object obj = sqlDataReader[0];
					if (obj != null && obj != DBNull.Value)
					{
						latestLUTConsolidated = (DateTime)obj;
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1698183276u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererBase.LatestLastUpdateTime, Exception: {0} : {1}", sqlCommand.Parameters["@CorrelationId"].Value.ToString(), ex);
			}
		}
		using SqlCommand sqlCommand2 = new SqlCommand();
		string dbSchema2;
		SqlSession profileDatabaseSqlSession2 = am.m_UPAProxy.GetProfileDatabaseSqlSession(am.PartitionID, out dbSchema2);
		sqlCommand2.CommandType = CommandType.StoredProcedure;
		sqlCommand2.SetCommandText(dbSchema2, "activityFeed_GetLatestLastUpdateTimePublished");
		sqlCommand2.Parameters.Add("@publisherPartitionId", SqlDbType.UniqueIdentifier).Value = am.PartitionID;
		sqlCommand2.Parameters.Add("@applicationIDs", SqlDbType.NVarChar, 1000).Value = stringBuilder.ToString();
		sqlCommand2.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		try
		{
			using SqlDataReader sqlDataReader2 = profileDatabaseSqlSession2.ExecuteReader(sqlCommand2);
			if (sqlDataReader2.HasRows && sqlDataReader2.Read())
			{
				object obj2 = sqlDataReader2[0];
				if (obj2 != null && obj2 != DBNull.Value)
				{
					latestLUTPublished = (DateTime)obj2;
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1698183277u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererBase.LatestLastUpdateTime, Exception: {0} : {1}", sqlCommand2.Parameters["@CorrelationId"].Value.ToString(), ex2);
		}
	}

	internal static void GetUsersColleaguesAndRights(ActivityManager am, UserProfileChangeCollection changeColl, int startIndex, out Dictionary<long, MinimalPerson> owners, out Dictionary<long, List<MinimalPerson>> colleaguesOfOwners, out int numChangesProcessed)
	{
		owners = new Dictionary<long, MinimalPerson>();
		colleaguesOfOwners = new Dictionary<long, List<MinimalPerson>>();
		numChangesProcessed = 0;
		List<long> list = new List<long>();
		int num = 0;
		if (am == null)
		{
			throw new ArgumentNullException("am");
		}
		if (changeColl.Count <= 0)
		{
			return;
		}
		checked
		{
			for (int i = startIndex; i < changeColl.Count; i++)
			{
				numChangesProcessed++;
				ProfileBaseChange profileBaseChange = changeColl[i];
				if (profileBaseChange != null && !list.Contains(profileBaseChange.RecordId))
				{
					list.Add(profileBaseChange.RecordId);
					num++;
					if (num >= am.MaxUsersPerGathererRun)
					{
						break;
					}
				}
			}
			if (num > 0)
			{
				GetUsersColleaguesAndRights(am, list, out owners, out colleaguesOfOwners);
			}
		}
	}

	public static void GetUsersColleaguesAndRights(ActivityManager am, List<long> bulkRecordIds, out Dictionary<long, MinimalPerson> owners, out Dictionary<long, List<MinimalPerson>> colleaguesOfOwners)
	{
		owners = new Dictionary<long, MinimalPerson>();
		colleaguesOfOwners = new Dictionary<long, List<MinimalPerson>>();
		int num = 0;
		while (num < bulkRecordIds.Count)
		{
			StringBuilder stringBuilder = new StringBuilder();
			do
			{
				if (num % 10 != 0)
				{
					stringBuilder.Append(";");
				}
				stringBuilder.Append(bulkRecordIds[num].ToString(CultureInfo.InvariantCulture));
				num = checked(num + 1);
			}
			while (num < bulkRecordIds.Count && num % 10 != 0);
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = am.m_UPAProxy.GetProfileDatabaseSqlSession(am.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_GetUsersColleaguesAndRights");
			sqlCommand.Parameters.Add("@partitionId", SqlDbType.UniqueIdentifier).Value = am.PartitionID;
			sqlCommand.Parameters.Add("@KeyValue", SqlDbType.NVarChar, 4000).Value = stringBuilder.ToString();
			sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				if (sqlDataReader.HasRows)
				{
					while (sqlDataReader.Read())
					{
						MinimalPerson minimalPerson = new MinimalPerson(am.PartitionID, sqlDataReader, colleagueInfoPresent: false);
						owners.Add(minimalPerson.RecordId, minimalPerson);
					}
				}
				if (!sqlDataReader.NextResult())
				{
					continue;
				}
				while (sqlDataReader.Read())
				{
					MinimalPerson minimalPerson2 = new MinimalPerson(am.PartitionID, sqlDataReader, colleagueInfoPresent: true);
					List<MinimalPerson> value = null;
					if (colleaguesOfOwners.TryGetValue(minimalPerson2.ColleagueRecordId, out value))
					{
						value.Add(minimalPerson2);
						continue;
					}
					value = new List<MinimalPerson>();
					value.Add(minimalPerson2);
					colleaguesOfOwners.Add(minimalPerson2.ColleagueRecordId, value);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1698183278u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererBase.LatestLastUpdateTime, Exception: {0} : {1}", sqlCommand.Parameters["@CorrelationId"].Value.ToString(), ex);
			}
		}
	}

	/// <summary>Distributes the specified events to all colleagues of event owners.</summary>
	/// <param name="objManager">The ActivityManager associated with this gatherer.</param>
	/// <param name="eventsToTryToMulticast">A list of ActivityEvent objects to multicast to colleagues of the event owners.</param>
	/// <param name="colleaguesOfOwners">A dictionary containing the colleague identifier for each owner and the associated list of colleagues. Each colleague is a <see cref="T:Microsoft.Office.Server.ActivityFeed.MinimalPerson" /> object.</param>
	/// <param name="eventsConsolidatedPerOwner">A dictionary containing the record identifier for each owner and that owner’s ActivityEvent objects. This is the output of this method.</param>
	public static void MulticastActivityEvents(ActivityManager objManager, List<ActivityEvent> eventsToTryToMulticast, Dictionary<long, List<MinimalPerson>> colleaguesOfOwners, out Dictionary<long, List<ActivityEvent>> eventsConsolidatedPerOwner)
	{
		eventsConsolidatedPerOwner = new Dictionary<long, List<ActivityEvent>>();
		if (eventsToTryToMulticast == null || eventsToTryToMulticast.Count <= 0 || colleaguesOfOwners == null || colleaguesOfOwners.Count <= 0)
		{
			return;
		}
		checked
		{
			for (int i = 0; i < eventsToTryToMulticast.Count; i++)
			{
				try
				{
					ActivityEvent activityEvent = eventsToTryToMulticast[i];
					if (activityEvent == null)
					{
						continue;
					}
					List<MinimalPerson> value = null;
					if (!colleaguesOfOwners.TryGetValue(activityEvent.EntityId, out value) || value == null || value.Count <= 0)
					{
						continue;
					}
					for (int j = 0; j < value.Count; j++)
					{
						MinimalPerson minimalPerson = value[j];
						if (minimalPerson != null && (activityEvent.ItemPrivacy & minimalPerson.ColleagueRights) != 0)
						{
							ActivityEvent activityEvent2 = new ActivityEvent(objManager, activityEvent.ActivityTypeId, "user", minimalPerson.RecordId, isPublished: false);
							ActivityTemplateVariable activityTemplateVariable = (activityEvent2.ATV = new ActivityTemplateVariable(activityEvent.ATV));
							activityEvent2.LastUpdateTime = activityEvent.LastUpdateTime;
							activityEvent2.ATV.Publisher = activityTemplateVariable.Owner.Clone();
							activityEvent2.ATV.Owner = minimalPerson.CreateEntity(objManager);
							activityEvent2.SaveATV();
							List<ActivityEvent> value2 = null;
							if (eventsConsolidatedPerOwner.TryGetValue(activityEvent2.EntityId, out value2))
							{
								value2.Add(activityEvent2);
								continue;
							}
							value2 = new List<ActivityEvent>();
							value2.Add(activityEvent2);
							eventsConsolidatedPerOwner.Add(activityEvent2.EntityId, value2);
						}
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1698183279u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.MulticastEvents, Exception: {0} : {1}", i.ToString(CultureInfo.InvariantCulture.NumberFormat), ex);
				}
			}
		}
	}

	/// <summary>Commits a list of ActivityEvent objects to the social database.</summary>
	/// <param name="events">A list of ActivityEvent objects.</param>
	/// <param name="startIndex">The location in the list where this method is to start committing items to the database.</param>
	/// <param name="numToWrite">The number of items to commit to the database.</param>
	public static void BatchWriteActivityEvents(List<ActivityEvent> events, int startIndex, int numToWrite)
	{
		if (events == null)
		{
			throw new ArgumentNullException("events");
		}
		checked
		{
			if (startIndex + numToWrite > events.Count)
			{
				throw new ArgumentException();
			}
			for (int i = startIndex; i < startIndex + numToWrite; i++)
			{
				try
				{
					events[i].Commit();
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1698183280u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.BatchWriteActivityEvents, Exception: {0} : {1}", i.ToString(CultureInfo.InvariantCulture.NumberFormat), ex);
				}
			}
		}
	}

	/// <summary>Converts a dictionary consisting of owner record identifiers and ActivityEvent objects into a list of ActivityEvents that can be batch written to the social database.</summary>
	/// <param name="eventsConsolidatedPerOwner">A dictionary consisting of owner record identifiers and ActivityEvent objects.</param>
	/// <param name="eventsConsolidated">A list of ActivityEvent objects. The output of this method.</param>
	public static void CollectActivityEventsToConsolidate(Dictionary<long, List<ActivityEvent>> eventsConsolidatedPerOwner, out List<ActivityEvent> eventsConsolidated)
	{
		eventsConsolidated = new List<ActivityEvent>();
		if (eventsConsolidatedPerOwner == null || eventsConsolidatedPerOwner.Count <= 0)
		{
			return;
		}
		Dictionary<long, List<ActivityEvent>>.Enumerator enumerator = eventsConsolidatedPerOwner.GetEnumerator();
		while (enumerator.MoveNext())
		{
			List<ActivityEvent> value = enumerator.Current.Value;
			if (value != null && value.Count > 0)
			{
				for (int i = 0; i < value.Count; i = checked(i + 1))
				{
					eventsConsolidated.Add(value[i]);
				}
			}
		}
	}

	internal static void ActivateActivityFeedsInPartition(Microsoft.Office.Server.Administration.UserProfileApplication upa, Guid partitionId)
	{
		ActivateActivityFeedsInPartition(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(upa), partitionId);
	}

	internal static void ActivateActivityFeedsInPartition(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy, Guid partitionId)
	{
		ActivityManager activityManager = null;
		try
		{
			activityManager = new ActivityManager(upaProxy, partitionId);
			ActivateActivityFeedsInPartition(activityManager);
		}
		finally
		{
			activityManager.Dispose();
		}
	}

	internal static void ActivateActivityFeedsInPartition(ActivityManager am)
	{
		if (!am.PrepareToAllowSchemaChanges())
		{
			throw new InvalidUpdateOperationException();
		}
		checked
		{
			for (int i = 0; i < 3; i++)
			{
				ActivityApplication activityApplication = am.ActivityApplications[Microsoft.Office.Server.ActivityFeed.ActivityFeedApplications.ActivityFeed_ApplicationNames[i]];
				if (activityApplication == null)
				{
					activityApplication = am.ActivityApplications.Create(Microsoft.Office.Server.ActivityFeed.ActivityFeedApplications.ActivityFeed_ApplicationNames[i]);
					activityApplication.Commit();
					activityApplication.Refresh(discardChanges: false);
				}
				for (int j = 0; j < Microsoft.Office.Server.ActivityFeed.ActivityFeedApplications.ActivityApplicationTypeAssociations[i].Length; j++)
				{
					int num = Microsoft.Office.Server.ActivityFeed.ActivityFeedApplications.ActivityApplicationTypeAssociations[i][j];
					ActivityType activityType = activityApplication.ActivityTypes[Microsoft.Office.Server.ActivityFeed.ActivityFeedTypes.ActivityFeedTypeNames[num]];
					if (activityType == null)
					{
						activityType = activityApplication.ActivityTypes.Create(Microsoft.Office.Server.ActivityFeed.ActivityFeedTypes.ActivityFeedTypeNames[num]);
						if (Microsoft.Office.Server.ActivityFeed.ActivityFeedTypes.ActivityTypeTemplateAssociations[num].Length == 2)
						{
							activityType.AllowRollup = true;
						}
						activityType.ActivityTypeNameLocStringResourceFile = "OsrvCore";
						activityType.ActivityTypeNameLocStringName = Microsoft.Office.Server.ActivityFeed.ActivityFeedTypes.ActivityFeedTypeResourceName[num];
						activityType.IsConsolidated = true;
						activityType.IsPublished = true;
						activityType.Commit();
						activityType.Refresh(discardChanges: false);
					}
					int num2 = Microsoft.Office.Server.ActivityFeed.ActivityFeedTypes.ActivityTypeTemplateAssociations[num][0];
					ActivityTemplate activityTemplate = activityType.ActivityTemplates[ActivityTemplatesCollection.CreateKey(isMultivalued: false)];
					if (activityTemplate == null)
					{
						activityTemplate = activityType.ActivityTemplates.Create(isMultivalued: false);
						activityTemplate.TitleFormatLocStringResourceFile = "OsrvCore";
						activityTemplate.TitleFormatLocStringName = Microsoft.Office.Server.ActivityFeed.ActivityFeedTemplates.ActivityFeedTemplateResourceKeyNames[num2];
						activityTemplate.Commit();
					}
					if (Microsoft.Office.Server.ActivityFeed.ActivityFeedTypes.ActivityTypeTemplateAssociations[num].Length > 1)
					{
						num2 = Microsoft.Office.Server.ActivityFeed.ActivityFeedTypes.ActivityTypeTemplateAssociations[num][1];
						activityTemplate = activityType.ActivityTemplates[ActivityTemplatesCollection.CreateKey(isMultivalued: true)];
						if (activityTemplate == null)
						{
							activityTemplate = activityType.ActivityTemplates.Create(isMultivalued: true);
							activityTemplate.TitleFormatLocStringResourceFile = "OsrvCore";
							activityTemplate.TitleFormatLocStringName = Microsoft.Office.Server.ActivityFeed.ActivityFeedTemplates.ActivityFeedTemplateResourceKeyNames[num2];
							activityTemplate.Commit();
						}
					}
				}
			}
		}
	}

	internal void ExecuteActivityFeedJob()
	{
		ActivityManager activityManager = null;
		try
		{
			activityManager = ((m_am == null) ? new ActivityManager(m_upaProxy, m_partitionId) : m_am);
			Stopwatch stopwatch = new Stopwatch();
			stopwatch.Start();
			ExecuteActivityFeedJob(activityManager);
			stopwatch.Stop();
			SPReliabilityMonitorBase.WriteStartTag(6586752u, "activityFeedJobDuration", null, default(Guid), SPLogType.Diagnostic, new Dictionary<string, object> { { "totalDurationMS", stopwatch.ElapsedMilliseconds } });
		}
		finally
		{
			if (activityManager != null && activityManager != m_am)
			{
				activityManager.Dispose();
			}
		}
	}

	internal static void ExecuteActivityFeedJob(ActivityManager am)
	{
		if (am.ActivityApplications != null && am.ActivityTypes != null)
		{
			GetLatestLastUpdateTime(am, out var latestLUTConsolidated, out var latestLUTPublished);
			DateTime previousRunTime = ((latestLUTConsolidated.CompareTo(latestLUTPublished) > 0) ? latestLUTConsolidated : latestLUTPublished);
			am.SetMySiteHostLanguage();
			Microsoft.Office.Server.ActivityFeed.ActivityFeedGathererProfile activityFeedGathererProfile = new Microsoft.Office.Server.ActivityFeed.ActivityFeedGathererProfile(am);
			activityFeedGathererProfile.ExecuteActivityFeedJob(previousRunTime);
			if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TagsAndNotesDeprecation))
			{
				Microsoft.Office.Server.ActivityFeed.ActivityFeedGathererSocial activityFeedGathererSocial = new Microsoft.Office.Server.ActivityFeed.ActivityFeedGathererSocial(am);
				activityFeedGathererSocial.ExecuteActivityFeedJob(previousRunTime);
			}
			if (am.TenantSiteHostCompatibilityLevel15OrGreater)
			{
				activityFeedGathererProfile.CreateChangeMarkerEvent();
				am.PostUsersSocialFeedPosts();
			}
		}
	}

	internal static void ActivateActivityFeedsCleanupInPartition(Microsoft.Office.Server.Administration.UserProfileApplication upa, Guid partitionId)
	{
	}

	internal void ExecuteActivityFeedCleanupJob()
	{
		ActivityManager am = ((m_am == null) ? new ActivityManager(m_upaProxy, m_partitionId) : m_am);
		ExecuteActivityFeedCleanupJob(am);
	}

	internal static void ExecuteActivityFeedCleanupJob(ActivityManager am)
	{
		if (am.ActivityApplications != null && am.ActivityTypes != null)
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = am.UserProfileApplicationProxy.UserProfileApplication;
			TimeSpan value = TimeSpan.FromSeconds(1209600.0);
			if (userProfileApplication != null)
			{
				value = TimeSpan.FromDays(userProfileApplication.DaysWorthOfActivityFeedsToKeep);
			}
			DateTime dateTime = DateTime.UtcNow.Subtract(value);
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				string dbSchema;
				SqlSession profileDatabaseSqlSession = am.m_UPAProxy.GetProfileDatabaseSqlSession(am.PartitionID, out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, "activityFeed_DeleteActivityEventsConsolidated");
				sqlCommand.Parameters.Add("@partitionId", SqlDbType.UniqueIdentifier).Value = am.PartitionID;
				sqlCommand.Parameters.Add("@minEventTime", SqlDbType.DateTime).Value = dateTime;
				sqlCommand.Parameters.Add("@batchSize", SqlDbType.Int).Value = am.MaxBatchSizeWrite;
				sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			}
			using (SqlCommand sqlCommand2 = new SqlCommand())
			{
				string dbSchema2;
				SqlSession profileDatabaseSqlSession2 = am.m_UPAProxy.GetProfileDatabaseSqlSession(am.PartitionID, out dbSchema2);
				sqlCommand2.CommandType = CommandType.StoredProcedure;
				sqlCommand2.SetCommandText(dbSchema2, "activityFeed_DeleteActivityEventsPublished");
				sqlCommand2.Parameters.Add("@partitionId", SqlDbType.UniqueIdentifier).Value = am.PartitionID;
				sqlCommand2.Parameters.Add("@minEventTime", SqlDbType.DateTime).Value = dateTime;
				sqlCommand2.Parameters.Add("@batchSize", SqlDbType.Int).Value = am.MaxBatchSizeWrite;
				sqlCommand2.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				profileDatabaseSqlSession2.ExecuteNonQuery(sqlCommand2);
			}
			ULS.SendTraceTag(1700885301u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityGathererProfile.CleanupActivityEvents successfully completed for Partition:{0}", am.PartitionID);
		}
	}
}
