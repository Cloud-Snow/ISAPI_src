using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Principal;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class ContentDBSynchronizer
{
	private Microsoft.Office.Server.UserProfiles.LogObj m_logObj;

	private SPContentDatabase m_cdb;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private SPJobState m_jobState;

	private Microsoft.Office.Server.UserProfiles.SyncType m_syncType;

	private List<Guid> m_failedSites;

	private WSSSyncUsageEntry m_usage;

	private List<Regex> m_ExcludedAccountsRegex;

	private bool JobStopped
	{
		get
		{
			if (m_jobState != null)
			{
				return m_jobState.ShouldStop;
			}
			return false;
		}
	}

	internal ContentDBSynchronizer(Microsoft.Office.Server.UserProfiles.LogObj.ELogType logType, SPContentDatabase cdb, SPJobState jobState, Microsoft.Office.Server.UserProfiles.SyncType syncType, WSSSyncUsageEntry usage, string[] excludedAccountsRegexStrings)
	{
		m_cdb = cdb;
		m_UserProfileApplicationProxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(m_cdb.WebApplication);
		m_logObj = new Microsoft.Office.Server.UserProfiles.LogObj(logType, cdb.WebApplication, cdb, m_UserProfileApplicationProxy.PerfmonInstanceHandle);
		m_jobState = jobState;
		m_syncType = syncType;
		m_usage = usage;
		m_ExcludedAccountsRegex = new List<Regex>();
		if (excludedAccountsRegexStrings == null)
		{
			return;
		}
		foreach (string text in excludedAccountsRegexStrings)
		{
			if (!string.IsNullOrEmpty(text))
			{
				try
				{
					m_ExcludedAccountsRegex.Add(new Regex(text, RegexOptions.IgnoreCase | RegexOptions.Compiled));
				}
				catch (ArgumentException ex)
				{
					ULS.SendTraceTag(2471073u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog("Regular expression {0} is not formatted correctly: {1}.", text, ex.ToString()));
				}
			}
		}
	}

	internal void GetChanges(string strChangeToken, SPChangeToken lastChangeToken, out List<Guid> sitesToSync, out List<Guid> deletedSitesList)
	{
		uint startTag = TaggingUtilities.ReserveTag(6161674u);
		uint successTag = TaggingUtilities.ReserveTag(6161675u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6161676u);
		string scenarioName = "WSSSync_ContentDBSynchronizer_GetChanges";
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("ChangeToken", strChangeToken);
		dictionary.Add("LastChangeToken", lastChangeToken);
		dictionary.Add("DBId", m_cdb.Id);
		dictionary.Add("DBName", m_cdb.Name);
		bool flag = false;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
		List<Guid> list = new List<Guid>();
		deletedSitesList = new List<Guid>();
		List<Guid> sitesInUserSyncQueue = m_cdb.GetSitesInUserSyncQueue(m_UserProfileApplicationProxy.SiteSyncMaxRetryCount);
		SPChangeToken sPChangeToken = null;
		if (!string.IsNullOrEmpty(strChangeToken))
		{
			try
			{
				sPChangeToken = new SPChangeToken(strChangeToken);
			}
			catch (FormatException)
			{
				flag = true;
				dictionary.Add(string.Format(CultureInfo.InvariantCulture, "FormatExp-DBId-{0}", new object[1] { m_cdb.Id }), string.Format(CultureInfo.InvariantCulture, "ContentDB Id:{0} Name:{1} change token is bad. Will enumerate all sites to find adds/deletes.", new object[2] { m_cdb.Id, m_cdb.Name }));
				ULS.SendTraceTag(2241693u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}", m_logObj.FormattedLog("ContentDB change token is bad.  Will enumerate all sites to find adds/deletes."));
			}
		}
		SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: false, AllChangeTypes: false);
		sPChangeQuery.ChangeTokenStart = sPChangeToken;
		sPChangeQuery.ChangeTokenEnd = lastChangeToken;
		sPChangeQuery.Add = true;
		sPChangeQuery.Restore = true;
		sPChangeQuery.Update = true;
		sPChangeQuery.Delete = true;
		sPChangeQuery.Site = true;
		try
		{
			foreach (SPChange item in Microsoft.Office.Server.UserProfiles.SynchChanges.AllCDBChangesFromQuery(m_logObj, m_cdb, sPChangeQuery))
			{
				if (!(item is SPChangeSite sPChangeSite))
				{
					continue;
				}
				switch (item.ChangeType)
				{
				case SPChangeType.Add:
				case SPChangeType.Restore:
					if (item.SiteId != Guid.Empty && !sitesInUserSyncQueue.Contains(item.SiteId) && !list.Contains(item.SiteId))
					{
						deletedSitesList.Remove(item.SiteId);
						list.Add(item.SiteId);
					}
					continue;
				case SPChangeType.Update:
					if (item.SiteId != Guid.Empty && !sitesInUserSyncQueue.Contains(item.SiteId) && !list.Contains(item.SiteId) && sPChangeSite != null && (sPChangeSite.IsRemovedReadLockChange || sPChangeSite.IsRemovedWriteLockChange))
					{
						list.Add(item.SiteId);
					}
					continue;
				}
				if (!(item.SiteId != Guid.Empty) || deletedSitesList.Contains(item.SiteId))
				{
					continue;
				}
				if (list.Contains(item.SiteId))
				{
					list.Remove(item.SiteId);
					continue;
				}
				deletedSitesList.Add(item.SiteId);
				if (sitesInUserSyncQueue.Contains(item.SiteId))
				{
					m_cdb.RemoveSiteFromUserSyncQueue(item.SiteId);
					sitesInUserSyncQueue.Remove(item.SiteId);
				}
			}
		}
		catch (SPException ex2)
		{
			flag = true;
			dictionary.Add(string.Format(CultureInfo.InvariantCulture, "Exp-DBId-{0}", new object[1] { m_cdb.Id }), string.Format(CultureInfo.InvariantCulture, "Exception occurred while trying to add new sites from database Id:{0} Name:{1}, Exception:{2}", new object[3]
			{
				m_cdb.Id,
				m_cdb.Name,
				ex2.ToString()
			}));
			ULS.SendTraceTag(2241694u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}", m_logObj.FormattedLog("Hit exception trying too add new sites: {0}.", ex2.ToString()));
			sPChangeToken = null;
		}
		if (sPChangeToken == null)
		{
			dictionary.Add(string.Format(CultureInfo.InvariantCulture, "EnumerateSites-DBId-{0}", new object[1] { m_cdb.Id }), m_cdb.Name);
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6161677u), string.Format(CultureInfo.InvariantCulture, "Enumerating all sites in content database Id:{0} Name:{1}", new object[2] { m_cdb.Id, m_cdb.Name }), dictionary);
			ULS.SendTraceTag(2241695u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}", m_logObj.FormattedLog("Enumerating all sites in the content database."));
			foreach (SPSite site in m_cdb.Sites)
			{
				if (site == null)
				{
					continue;
				}
				using (site)
				{
					if (!sitesInUserSyncQueue.Contains(site.ID) && !list.Contains(site.ID))
					{
						list.Add(site.ID);
					}
				}
			}
		}
		m_cdb.AddSitesToUserSyncQueue(forceSync: true, list);
		sitesToSync = new List<Guid>();
		sitesToSync.AddRange(list);
		sitesToSync.AddRange(sitesInUserSyncQueue);
		if (flag)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6161678u), "WSSSync_ContentDBSynchronizer_GetChanges had Unxpected Failure(s)", dictionary);
		}
		else
		{
			sPReliabilityMonitor.Success(dictionary);
		}
	}

	private void StartContentDBSynch(out string strCurrentChangeToken, out DateTime lastSyncTime)
	{
		strCurrentChangeToken = string.Empty;
		lastSyncTime = DateTime.MinValue;
		if ((m_syncType & Microsoft.Office.Server.UserProfiles.SyncType.WssSync) == Microsoft.Office.Server.UserProfiles.SyncType.WssSync)
		{
			lastSyncTime = m_cdb.LastProfileSyncTime;
			strCurrentChangeToken = m_cdb.LastProfileSyncChangeToken;
		}
		else if ((m_syncType & Microsoft.Office.Server.UserProfiles.SyncType.LanguageAndRegion) == Microsoft.Office.Server.UserProfiles.SyncType.LanguageAndRegion)
		{
			lastSyncTime = m_cdb.LastLanguageAndRegionSyncTime;
		}
	}

	private void SychronizeNewSites(List<Guid> sitesToSync)
	{
		uint startTag = TaggingUtilities.ReserveTag(6161679u);
		uint successTag = TaggingUtilities.ReserveTag(6161680u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6161681u);
		string scenarioName = "WSSSync_ContentDBSynchronizer_SychronizeNewSites";
		Dictionary<Guid, string> dictionary = new Dictionary<Guid, string>();
		Dictionary<Guid, StringBuilder> dictionary2 = new Dictionary<Guid, StringBuilder>();
		Dictionary<Guid, string> dictionary3 = new Dictionary<Guid, string>();
		Dictionary<Guid, string> dictionary4 = new Dictionary<Guid, string>();
		Dictionary<string, object> dictionary5 = new Dictionary<string, object>();
		bool flag = false;
		checked
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary5);
			m_failedSites = new List<Guid>();
			ULS.SendTraceTag(791501u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog("{0} new sites were schedule for a full sync in database {1}.", sitesToSync.Count, m_cdb.Id));
			foreach (Guid item in sitesToSync)
			{
				string text = null;
				Guid guid = Guid.Empty;
				if (JobStopped)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6161682u), "User Profile to SharePoint Full Synchronization Timer Job Stopped");
					break;
				}
				try
				{
					using SPSite sPSite = new SPSite(item);
					text = sPSite.Url;
					guid = ((sPSite.SiteSubscription != null) ? ((Guid)sPSite.SiteSubscription.Id) : Guid.Empty);
					if (sPSite.IsReadLocked || sPSite.WriteLocked)
					{
						if (!dictionary.ContainsKey(item))
						{
							dictionary.Add(item, string.Format(CultureInfo.InvariantCulture, "Site Id:{0} Url:{1} for Partition:{2} is locked and did not get synced", new object[3] { item, text, guid }));
						}
						if (m_usage != null)
						{
							m_usage.NumSitesSkipped++;
						}
						ULS.SendTraceTag(2471075u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog(sPSite, "ProfSynch: skipping site ID {0} due to read or write lock.", item));
						continue;
					}
					SPServiceContext context = SPServiceContext.GetContext(sPSite);
					Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(context);
					Guid guid2 = rawPartitionID;
					if (!m_UserProfileApplicationProxy.DoesTenantExist(guid2))
					{
						string value = string.Format(CultureInfo.InvariantCulture, "Site with Site Id:{0} Url:{1} partitionId:{2} is not in the profile store;", new object[3] { item, text, guid2 });
						if (dictionary2.ContainsKey(guid2))
						{
							dictionary2[guid2].AppendLine(value);
						}
						else
						{
							StringBuilder stringBuilder = new StringBuilder();
							stringBuilder.AppendLine(value);
							dictionary2.Add(guid2, stringBuilder);
						}
						ULS.SendTraceTag(2380962u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog(sPSite, "ProfSynch: skipping site with partition {0} not in the profile store.", guid2));
					}
					else
					{
						Microsoft.Office.Server.UserProfiles.UserSynchronizer userSynchronizer = new Microsoft.Office.Server.UserProfiles.UserSynchronizer(sPSite, m_logObj, m_UserProfileApplicationProxy, m_usage, Microsoft.Office.Server.UserProfiles.SyncType.WssSync | Microsoft.Office.Server.UserProfiles.SyncType.LanguageAndRegion);
						userSynchronizer.SynchFull();
						if (m_usage != null)
						{
							m_usage.NumSitesNeedFullSync++;
						}
						m_cdb.RemoveSiteFromUserSyncQueue(sPSite.ID);
					}
				}
				catch (FileNotFoundException)
				{
					if (!dictionary3.ContainsKey(item))
					{
						dictionary3.Add(item, string.Format(CultureInfo.InvariantCulture, "Site Id:{0} Url:{1} PartitionId:{2} was not found", new object[3] { item, text, guid }));
					}
					ULS.SendTraceTag(791503u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog("Site with ID {0} was not found in the farm", item));
					m_cdb.RemoveSiteFromUserSyncQueue(item);
					if (m_usage != null)
					{
						m_usage.NumSitesFailed++;
					}
				}
				catch (Exception ex2)
				{
					if (!dictionary4.ContainsKey(item))
					{
						dictionary4.Add(item, string.Format(CultureInfo.InvariantCulture, "Site Id:{0} Url:{1} failed to sync with Exception:{2}", new object[3]
						{
							item,
							text,
							ex2.ToString()
						}));
					}
					ULS.SendTraceTag(791504u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog("Site with ID {0} could not be synchronized: {1}", item, ex2.ToString()));
					m_cdb.WriteFailedSiteInUserSyncQueue(item, m_UserProfileApplicationProxy.SiteSyncMaxRetryCount, ex2.Message);
					m_failedSites.Add(item);
					if (m_usage != null)
					{
						m_usage.NumSitesFailed++;
					}
				}
			}
			if (dictionary.Count > 0)
			{
				flag = true;
				StringBuilder stringBuilder2 = new StringBuilder();
				stringBuilder2.AppendLine(string.Format(CultureInfo.InvariantCulture, "{0} Locked sites that were not synced ", new object[1] { dictionary.Count }));
				foreach (KeyValuePair<Guid, string> item2 in dictionary)
				{
					stringBuilder2.AppendLine(item2.Value);
				}
				dictionary5.Add("LockedSites", stringBuilder2.ToString());
				ULS.SendTraceTag(6161683u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, stringBuilder2.ToString());
			}
			if (dictionary2.Count > 0)
			{
				flag = true;
				StringBuilder stringBuilder3 = new StringBuilder();
				stringBuilder3.AppendLine(string.Format(CultureInfo.InvariantCulture, "{0} Site partitionIds not found in the profile store ", new object[1] { dictionary2.Count }));
				foreach (KeyValuePair<Guid, StringBuilder> item3 in dictionary2)
				{
					stringBuilder3.AppendLine(item3.Value.ToString());
				}
				dictionary5.Add("MissingPartitionIds", stringBuilder3.ToString());
				ULS.SendTraceTag(6161684u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, stringBuilder3.ToString());
			}
			if (dictionary3.Count > 0)
			{
				flag = true;
				StringBuilder stringBuilder4 = new StringBuilder();
				stringBuilder4.AppendLine(string.Format(CultureInfo.InvariantCulture, "{0} Sites that were not found ", new object[1] { dictionary3.Count }));
				foreach (KeyValuePair<Guid, string> item4 in dictionary3)
				{
					stringBuilder4.AppendLine(item4.Value);
				}
				dictionary5.Add("NotFoundSites", stringBuilder4.ToString());
				ULS.SendTraceTag(6161685u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, stringBuilder4.ToString());
			}
			if (dictionary4.Count > 0)
			{
				flag = true;
				StringBuilder stringBuilder5 = new StringBuilder();
				stringBuilder5.AppendLine(string.Format(CultureInfo.InvariantCulture, "{0} Sites that failed to sync with an exception ", new object[1] { dictionary4.Count }));
				foreach (KeyValuePair<Guid, string> item5 in dictionary4)
				{
					stringBuilder5.AppendLine(item5.Value);
				}
				dictionary5.Add("FailedSites", stringBuilder5.ToString());
				ULS.SendTraceTag(6161686u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, stringBuilder5.ToString());
			}
			if (flag)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6161687u), "WSSSync_ContentDBSynchronizer_SychronizeNewSites had Unxpected Failure(s)", dictionary5);
			}
			else
			{
				sPReliabilityMonitor.Success(dictionary5);
			}
		}
	}

	private void SychronizeModifiedProfiles(Guid partitionID, DateTime lastRunTime, out DateTime sqlTime)
	{
		uint startTag = TaggingUtilities.ReserveTag(6161688u);
		uint successTag = TaggingUtilities.ReserveTag(6161689u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6161690u);
		string scenarioName = "WSSSync_ContentDBSynchronizer_SychronizeModifiedProfiles";
		Dictionary<Guid, string> dictionary = new Dictionary<Guid, string>();
		Dictionary<Guid, string> dictionary2 = new Dictionary<Guid, string>();
		Dictionary<Guid, string> dictionary3 = new Dictionary<Guid, string>();
		Dictionary<string, object> dictionary4 = new Dictionary<string, object>();
		bool flag = false;
		dictionary4.Add("PartitionID", partitionID);
		dictionary4.Add("lastRunTime", lastRunTime);
		checked
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary4);
			if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(1651389235u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}", m_logObj.FormattedLog("ContentDB sync started for profiles of partition {0}.", partitionID));
			}
			sqlTime = lastRunTime;
			long currentRecordId = 0L;
			bool flag2 = DateTime.UtcNow.Subtract(lastRunTime).Days <= m_UserProfileApplicationProxy.DaysWorthOfEventsToKeep;
			if (!flag2)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6161691u), string.Format(CultureInfo.InvariantCulture, "Change log is not used in ContentDB sync of partition {0}. Last Run Time:{1}", new object[2] { partitionID, lastRunTime }), dictionary4);
				ULS.SendTraceTag(4580946u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}", m_logObj.FormattedLog("Change log is not used in ContentDB sync of partition {0}.", partitionID));
				if (m_UserProfileApplicationProxy.WSSProfileBatchSize > 1)
				{
					currentRecordId = -1L;
				}
			}
			DateTime currentSyncTime;
			long totalCount;
			IList<UserProfile> changedProfiles = GetChangedProfiles(flag2, lastRunTime, currentRecordId, partitionID, out currentSyncTime, out currentRecordId, out totalCount);
			DateTime dateTime = currentSyncTime;
			bool flag3 = currentRecordId >= 0;
			List<Guid> list = new List<Guid>();
			if (m_failedSites != null)
			{
				list.AddRange(m_failedSites);
			}
			bool flag4 = true;
			if (totalCount > 0)
			{
				bool flag5 = !string.IsNullOrEmpty(SPUtility.GetProviderName(changedProfiles[0].AccountName));
				bool useClaimsAuthentication = m_cdb.WebApplication.UseClaimsAuthentication;
				flag4 = flag5 == useClaimsAuthentication;
			}
			DateTime dateTime2 = lastRunTime;
			while (totalCount > 0)
			{
				ULS.SendTraceTag(791506u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog("Found {0} modified users for tenant {1}.", changedProfiles.Count, partitionID));
				if (m_usage != null)
				{
					m_usage.NumModifiedProfiles += changedProfiles.Count;
				}
				List<byte[]> userSids;
				Dictionary<string, UserProfile> dictionary5;
				if (flag4)
				{
					userSids = changedProfiles.Select((UserProfile u) => u.SID()).ToList();
					dictionary5 = changedProfiles.ToDictionary((UserProfile u) => BitConverter.ToString(u.SID()), (UserProfile u) => u);
				}
				else
				{
					Dictionary<string, byte[]> profileIdToSidDictionary = changedProfiles.ToDictionary((UserProfile u) => u.AccountName, (UserProfile u) => ConvertSIDToWindowsClaimsSID(u.SID()));
					userSids = profileIdToSidDictionary.Values.ToList();
					dictionary5 = changedProfiles.ToDictionary((UserProfile u) => BitConverter.ToString(profileIdToSidDictionary[u.AccountName]), (UserProfile u) => u);
				}
				SortedList<Guid, SortedList<int, byte[]>> sitesFromSids = m_cdb.GetSitesFromSids(userSids, m_UserProfileApplicationProxy.IgnoreIsActiveFlag);
				Dictionary<UserProfile, SPRegionalSettings> userRegionalSettingsCache = new Dictionary<UserProfile, SPRegionalSettings>();
				Dictionary<UserProfile, SPLanguageSettings> userLanguageSettingsCache = new Dictionary<UserProfile, SPLanguageSettings>();
				foreach (Guid key in sitesFromSids.Keys)
				{
					if (JobStopped)
					{
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6161692u), "Synchronization Timer Job Stopped");
						break;
					}
					try
					{
						if (list.Contains(key))
						{
							continue;
						}
						SortedList<int, byte[]> sortedList = sitesFromSids[key];
						SortedList<int, UserProfile> sortedList2 = new SortedList<int, UserProfile>();
						foreach (int key2 in sortedList.Keys)
						{
							UserProfile value = dictionary5[BitConverter.ToString(sortedList[key2])];
							sortedList2.Add(key2, value);
						}
						using SPSite sPSite = new SPSite(key);
						if (sPSite.IsReadLocked || sPSite.WriteLocked)
						{
							if (!dictionary.ContainsKey(key))
							{
								dictionary.Add(key, string.Format(CultureInfo.InvariantCulture, "Site with Id:{0} Url:{1} failed to sync because it is locked ", new object[2] { sPSite.ID, sPSite.Url }));
							}
							list.Add(key);
							if (m_usage != null)
							{
								m_usage.NumSitesSkipped++;
							}
							ULS.SendTraceTag(2471104u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog(sPSite, "ProfSynch: skipping site with ID {0} due to read or write lock.", key));
							continue;
						}
						SPServiceContext context = SPServiceContext.GetContext(sPSite);
						Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(context);
						Guid guid = rawPartitionID;
						if (partitionID != guid)
						{
							if (!dictionary2.ContainsKey(key))
							{
								dictionary2.Add(key, string.Format(CultureInfo.InvariantCulture, "Site with ID {0} belonging to tenant {1} had a user from tenant {2} ", new object[3] { key, guid, partitionID }));
							}
							list.Add(key);
							if (m_usage != null)
							{
								m_usage.NumSitesSkipped++;
							}
							ULS.SendTraceTag(2422156u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog("Site with ID {0} belonging to tenant {1} had a user from tenant {2}", key, guid, partitionID));
						}
						else if ((m_syncType & Microsoft.Office.Server.UserProfiles.SyncType.WssSync) == Microsoft.Office.Server.UserProfiles.SyncType.WssSync)
						{
							UserProfileManager mgr = new UserProfileManager(context);
							Microsoft.Office.Server.UserProfiles.PropMigrationDataCollection propMigrationDataCollection = Microsoft.Office.Server.UserProfiles.PropMigrationDataCollection.CreatePropMigrationData(mgr);
							if (!sPSite.RootWeb.Properties.ContainsKey("profileSchemaVersion") || !sPSite.RootWeb.Properties["profileSchemaVersion"].Equals(propMigrationDataCollection.SchemaVersion.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal))
							{
								ULS.SendTraceTag(1714000u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog("Profile schema has changed, forcing full sync of site {0}", sPSite.ID));
								if (m_usage != null)
								{
									m_usage.NumSitesNeedFullSync++;
								}
								Microsoft.Office.Server.UserProfiles.UserSynchronizer userSynchronizer = new Microsoft.Office.Server.UserProfiles.UserSynchronizer(sPSite, m_logObj, m_UserProfileApplicationProxy, m_usage, m_syncType);
								List<Guid> list2 = new List<Guid>();
								list2.Add(sPSite.ID);
								m_cdb.AddSitesToUserSyncQueue(forceSync: false, list2);
								userSynchronizer.SynchFull();
								m_cdb.RemoveSiteFromUserSyncQueue(sPSite.ID);
							}
							else
							{
								if (m_usage != null)
								{
									m_usage.NumSitesProcessed++;
								}
								CopyUsers(sortedList2, sPSite, userRegionalSettingsCache, userLanguageSettingsCache);
							}
						}
						else if ((m_syncType & Microsoft.Office.Server.UserProfiles.SyncType.LanguageAndRegion) == Microsoft.Office.Server.UserProfiles.SyncType.LanguageAndRegion)
						{
							CopyUsers(sortedList2, sPSite, userRegionalSettingsCache, userLanguageSettingsCache);
						}
					}
					catch (Exception ex)
					{
						if (!dictionary3.ContainsKey(key))
						{
							dictionary3.Add(key, string.Format(CultureInfo.InvariantCulture, "Failed to sync site ID:{0} with Exception:{1} ", new object[2]
							{
								key,
								ex.ToString()
							}));
						}
						ULS.SendTraceTag(1714001u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog("Failed to synchronize site with ID {0}; exception: {1}", key, ex.ToString()));
						m_cdb.WriteFailedSiteInUserSyncQueue(key, m_UserProfileApplicationProxy.SiteSyncMaxRetryCount, ex.Message);
						list.Add(key);
						if (m_usage != null)
						{
							m_usage.NumSitesFailed++;
						}
					}
				}
				if (JobStopped)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6161693u), "Synchronization Timer Job Stopped");
					break;
				}
				dateTime2 = currentSyncTime;
				if (currentRecordId == -1)
				{
					currentRecordId = -2L;
				}
				changedProfiles = GetChangedProfiles(flag2, (flag2 || flag3) ? dateTime2 : lastRunTime, currentRecordId, partitionID, out currentSyncTime, out currentRecordId, out totalCount);
			}
			if (JobStopped)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6161694u), string.Format(CultureInfo.InvariantCulture, "Synchronization Timer Job stopped before completion of ContentDB sync of partition {0}. ", new object[1] { partitionID }), dictionary4);
				ULS.SendTraceTag(4580947u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}", m_logObj.FormattedLog("Job stopped before completion of ContentDB sync of partition {0}.", partitionID));
				sqlTime = ((flag2 || flag3) ? dateTime2 : lastRunTime);
			}
			else
			{
				sqlTime = ((flag2 || flag3) ? currentSyncTime : dateTime);
			}
			if (dictionary.Count > 0)
			{
				flag = true;
				StringBuilder stringBuilder = new StringBuilder();
				stringBuilder.AppendLine(string.Format(CultureInfo.InvariantCulture, "{0} Locked sites that failed to sync for partition:{1} ", new object[2] { dictionary.Count, partitionID }));
				foreach (KeyValuePair<Guid, string> item in dictionary)
				{
					stringBuilder.AppendLine(item.Value);
				}
				dictionary4.Add("LockedSites", stringBuilder.ToString());
				ULS.SendTraceTag(6161695u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, stringBuilder.ToString());
			}
			if (dictionary2.Count > 0)
			{
				flag = true;
				StringBuilder stringBuilder2 = new StringBuilder();
				stringBuilder2.AppendLine(string.Format(CultureInfo.InvariantCulture, "{0} Sites with users from another tenant that were not synced for partition:{1} ", new object[2] { dictionary2.Count, partitionID }));
				foreach (KeyValuePair<Guid, string> item2 in dictionary2)
				{
					stringBuilder2.AppendLine(item2.Value);
				}
				dictionary4.Add("SitesWithUserFromAnotherTenant", stringBuilder2.ToString());
				ULS.SendTraceTag(6161696u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, stringBuilder2.ToString());
			}
			if (dictionary3.Count > 0)
			{
				flag = true;
				StringBuilder stringBuilder3 = new StringBuilder();
				stringBuilder3.AppendLine(string.Format(CultureInfo.InvariantCulture, "{0} Sites that failed to sync with an exception for partition:{1} ", new object[2] { dictionary3.Count, partitionID }));
				foreach (KeyValuePair<Guid, string> item3 in dictionary3)
				{
					stringBuilder3.AppendLine(item3.Value);
				}
				dictionary4.Add("FailedSites", stringBuilder3.ToString());
				ULS.SendTraceTag(6161697u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, stringBuilder3.ToString());
			}
			if (flag)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6161698u), "WSSSync_ContentDBSynchronizer_SychronizeModifiedProfiles had Unxpected Failure(s)", dictionary4);
			}
			else
			{
				sPReliabilityMonitor.Success(dictionary4);
			}
		}
	}

	private IList<UserProfile> GetChangedProfiles(bool useChangeLog, DateTime lastSyncTime, long lastRecordId, Guid partitionID, out DateTime currentSyncTime, out long currentRecordId, out long totalCount)
	{
		List<UserProfile> list = new List<UserProfile>();
		UserProfile[] array = Microsoft.Office.Server.UserProfiles.UserSynchronizer.GetChangedProfiles(useChangeLog, lastSyncTime, lastRecordId, m_UserProfileApplicationProxy, partitionID, out currentSyncTime, out currentRecordId, m_syncType, m_ExcludedAccountsRegex, m_logObj).ToArray();
		if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.WssSyncSkipDuplicatePUIDs) && ServerApplication.IsSPO)
		{
			array = array.OrderBy((UserProfile x) => BitConverter.ToString(x.BinaryID)).ToArray();
		}
		int num = 0;
		bool flag = false;
		int num2 = 0;
		int num3 = 0;
		int num4 = 0;
		UserProfile[] array2 = array;
		checked
		{
			foreach (UserProfile userProfile in array2)
			{
				if (string.IsNullOrEmpty(userProfile.AccountName))
				{
					ULS.SendTraceTag(5017797u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "WSSSyncJob.GetChangedProfiles:: Skipping sync of profile [PartitionId={0}, RecordId={1}] becuase AccountName is empty.", partitionID, userProfile.RecordId);
					num3++;
					flag = false;
				}
				else if (ServerApplication.IsSPO && Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.WssSyncSkipNonClaimsEncodedAccounts) && !SPClaimProviderManager.IsEncodedClaim(userProfile.AccountName))
				{
					ULS.SendTraceTag(8183873u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "WSSSyncJob.GetChangedProfiles:: Skipping sync of profile [PartitionId={0}, RecordId={1}] because AccountName is NOT claims encoded.", partitionID, userProfile.RecordId);
					num4++;
					flag = false;
				}
				else if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.WssSyncSkipDuplicatePUIDs) && (flag || (ServerApplication.IsSPO && num2 + 1 < array.Length && StructuralComparisons.StructuralEqualityComparer.Equals(userProfile.BinaryID, array[num2 + 1].BinaryID))))
				{
					if (flag)
					{
						flag = false;
					}
					else
					{
						ULS.SendTraceTag(8183874u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "WSSSyncJob.GetChangedProfiles:: Skipping sync of profile [PartitionId={0}, RecordId={1}, Duplicate PUID={2} with RecordID={3}] because There is a duplicate PUID corruption.", partitionID, userProfile.RecordId, BitConverter.ToString(userProfile.BinaryID), array[num2 + 1].RecordId);
						flag = true;
					}
					num++;
				}
				else
				{
					list.Add(userProfile);
				}
				num2++;
			}
			if (num3 > 0)
			{
				if (m_usage != null)
				{
					m_usage.NumUsersFailed += num3;
				}
				string output = string.Format(CultureInfo.InvariantCulture, "WSSSyncJob.GetChangedProfiles:: A total of [{0} out of {1}] profiles were skipped from [PartitionId={2}] because AccountName is empty.", new object[3] { num3, array.Length, partitionID });
				ULS.SendTraceTag(5017798u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, output);
			}
			if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.WssSyncSkipNonClaimsEncodedAccounts) && num4 > 0)
			{
				string output2 = string.Format(CultureInfo.InvariantCulture, "WSSSyncJob.GetChangedProfiles:: A total of [{0} out of {1}] profiles were skipped from [PartitionId={2}] because AccountName was NOT claims encoded.", new object[3] { num4, array.Length, partitionID });
				ULS.SendTraceTag(8183875u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, output2);
			}
			if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.WssSyncSkipDuplicatePUIDs) && num > 0)
			{
				if (m_usage != null)
				{
					m_usage.NumUsersFailed += num;
				}
				string output3 = string.Format(CultureInfo.InvariantCulture, "WSSSyncJob.GetChangedProfiles:: A total of [{0} out of {1}] profiles were skipped from [PartitionId={2}] because they had duplicate PUID corruption.", new object[3] { num, array.Length, partitionID });
				ULS.SendTraceTag(8183876u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, output3);
			}
			totalCount = list.Count;
			array = null;
			return list;
		}
	}

	private List<Guid> GetPartitionIDsToSync(bool isPartitioned)
	{
		List<Guid> list = null;
		if (isPartitioned)
		{
			return ((IEnumerable<SPSiteSubscription>)m_cdb.SiteSubscriptions).Select((Func<SPSiteSubscription, Guid>)((SPSiteSubscription s) => s.Id)).ToList();
		}
		return m_UserProfileApplicationProxy.PartitionIDs;
	}

	public static byte[] ConvertSIDToWindowsClaimsSID(byte[] sid)
	{
		try
		{
			SecurityIdentifier securityIdentifier = new SecurityIdentifier(sid, 0);
			string fullUserKeyFromUserSid = SPActiveDirectoryClaimProvider.GetFullUserKeyFromUserSid(securityIdentifier.ToString().ToLowerInvariant());
			return new UTF8Encoding().GetBytes(fullUserKeyFromUserSid);
		}
		catch (Exception)
		{
			return sid;
		}
	}

	private void CopyUsers(SortedList<int, UserProfile> profileList, SPSite site, Dictionary<UserProfile, SPRegionalSettings> userRegionalSettingsCache, Dictionary<UserProfile, SPLanguageSettings> userLanguageSettingsCache)
	{
		Microsoft.Office.Server.UserProfiles.ProfileCopier profileCopier = new Microsoft.Office.Server.UserProfiles.ProfileCopier(m_logObj, m_syncType);
		profileCopier.Copy(site, profileList, null, m_UserProfileApplicationProxy, m_usage, userRegionalSettingsCache, userLanguageSettingsCache);
		profileCopier.ThrowOnAllFailed();
	}

	private void UpdateContentDBChangeToken(string strCurrentChangeToken)
	{
		SPContentDatabase sPContentDatabase = m_cdb.WebApplication.Farm.GetObject(m_cdb.Id) as SPContentDatabase;
		sPContentDatabase.LastProfileSyncChangeToken = strCurrentChangeToken;
	}

	private void FinishContentDBSynch(DateTime finishTime)
	{
		SPContentDatabase sPContentDatabase = m_cdb.WebApplication.Farm.GetObject(m_cdb.Id) as SPContentDatabase;
		if ((m_syncType & Microsoft.Office.Server.UserProfiles.SyncType.WssSync) == Microsoft.Office.Server.UserProfiles.SyncType.WssSync)
		{
			sPContentDatabase.LastProfileSyncTime = finishTime;
		}
		if ((m_syncType & Microsoft.Office.Server.UserProfiles.SyncType.LanguageAndRegion) == Microsoft.Office.Server.UserProfiles.SyncType.LanguageAndRegion)
		{
			sPContentDatabase.LastLanguageAndRegionSyncTime = finishTime;
		}
	}

	internal void SynchContentDB()
	{
		uint startTag = TaggingUtilities.ReserveTag(6161699u);
		uint successTag = TaggingUtilities.ReserveTag(6161728u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6161729u);
		string scenarioName = "WSSSync_ContentDBSynchronizer_SynchContentDB";
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("DBId", m_cdb.Id);
		dictionary.Add("DBName", m_cdb.Name);
		checked
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
			if (m_UserProfileApplicationProxy == null || m_UserProfileApplicationProxy.AppStatus != SPObjectStatus.Online)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6161730u), string.Format(CultureInfo.InvariantCulture, "Aborting profile synchronization due to Null UserProfileApplicationProxy or non-online UserProfileApplication for Database Id:{0} Database Name:{1}", new object[2] { m_cdb.Id, m_cdb.Name }));
				ULS.SendTraceTag(1869117033u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Aborting profile synchronization for content DB {0} due to null UserProfileApplicationProxy or non-online UserProfileApplication", m_cdb.Id);
				return;
			}
			ULS.SendTraceTag(1869117037u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog("Beginning synch of ContentDB"));
			string strCurrentChangeToken = string.Empty;
			DateTime lastSyncTime = DateTime.MinValue;
			SPChangeToken sPChangeToken = null;
			StartContentDBSynch(out strCurrentChangeToken, out lastSyncTime);
			if ((m_syncType & Microsoft.Office.Server.UserProfiles.SyncType.WssSync) == Microsoft.Office.Server.UserProfiles.SyncType.WssSync)
			{
				sPChangeToken = m_cdb.CurrentChangeToken;
				if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
				{
					ULS.SendTraceTag(791510u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}", m_logObj.FormattedLog("ContentDB sync started with CT={0}, target is {1}.", (strCurrentChangeToken == null) ? "null" : strCurrentChangeToken, sPChangeToken.ToString()));
				}
				GetChanges(strCurrentChangeToken, sPChangeToken, out var sitesToSync, out var _);
				UpdateContentDBChangeToken(sPChangeToken.ToString());
				if (!JobStopped)
				{
					SychronizeNewSites(sitesToSync);
				}
			}
			DateTime dateTime = DateTime.MinValue;
			bool flag = SPServiceApplicationProxyUtilities.GetPartitionOptions(m_UserProfileApplicationProxy) == SPPartitionOptions.UniquePartitionPerSubscription;
			List<Guid> partitionIDsToSync = GetPartitionIDsToSync(flag);
			foreach (Guid item in partitionIDsToSync)
			{
				if (!JobStopped)
				{
					DateTime sqlTime = DateTime.MinValue;
					try
					{
						SychronizeModifiedProfiles(item, lastSyncTime, out sqlTime);
					}
					catch (PartitionNotFoundException ex)
					{
						ULS.SendTraceTag(8271319u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "A tenant found in the content DB does not exist in the UPA database: {0}", ex);
						continue;
					}
					if (dateTime == DateTime.MinValue || dateTime > sqlTime)
					{
						dateTime = sqlTime;
					}
					if (m_usage != null)
					{
						m_usage.NumTenants++;
					}
					continue;
				}
				break;
			}
			if (!JobStopped || !flag)
			{
				if (dateTime != DateTime.MinValue)
				{
					FinishContentDBSynch(dateTime);
				}
				else if (partitionIDsToSync.Count == 0)
				{
					FinishContentDBSynch(DateTime.UtcNow);
				}
				ULS.SendTraceTag(1869117040u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog("Finished synch of ContentDB."));
				ULS.PerfmonInstanceEvent(m_logObj.PerfmonInstanceHandle, PCID.WssSynchContentDBProcessRate);
			}
			else
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6161731u), "Synchronization Timer job was stopped before it finished.");
				ULS.SendTraceTag(1714778163u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog("Synchronization job was stopped before it finished."));
			}
			sPReliabilityMonitor.Success(dictionary);
		}
	}
}
