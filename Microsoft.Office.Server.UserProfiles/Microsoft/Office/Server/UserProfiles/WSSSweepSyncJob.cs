using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[Guid("2D22D50B-7E72-40F8-AF20-2A9A566BCED8")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class WSSSweepSyncJob : Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob
{
	[Persisted]
	private DateTime m_lastExceptionTime = DateTime.MinValue;

	private Microsoft.Office.Server.UserProfiles.LogObj m_log;

	private Microsoft.Office.Server.UserProfiles.SynchChanges m_cdbChanges;

	public override string JobDisplayName => StringResourceManager.GetString("Job_SweepSync_Title");

	public override string JobDescription => StringResourceManager.GetString("Job_SweepSync_Desc");

	public override SPSchedule DefaultSchedule => new SPMinuteSchedule();

	public WSSSweepSyncJob()
	{
	}

	internal WSSSweepSyncJob(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy)
		: base(proxy, "SweepSync")
	{
	}

	private static string GetLastSweepToken(SPContentDatabase contentDatabase)
	{
		return contentDatabase.LastSweepSyncChangeToken;
	}

	private static void WriteNextStartSweepToken(SPContentDatabase contentDatabase, SPChangeToken tokLast)
	{
		SPContentDatabase sPContentDatabase = contentDatabase.WebApplication.Farm.GetObject(contentDatabase.Id) as SPContentDatabase;
		sPContentDatabase.LastSweepSyncChangeToken = tokLast.ToString();
	}

	public override void Execute()
	{
		bool flag = DateTime.UtcNow.Subtract(m_lastExceptionTime).Minutes >= 60;
		if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(791565u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "In SweepSynch execute with profile application proxy {0}.", base.UserProfileApplicationProxy.Name);
		}
		foreach (SPWebApplication webApplication in SPFarm.Local.Services.GetValue<SPWebService>(string.Empty).WebApplications)
		{
			if (base.JobState.ShouldStop)
			{
				break;
			}
			if (Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.ExcludedWebApplications.Contains(webApplication.Id))
			{
				continue;
			}
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(webApplication);
			if (proxy == null || proxy.Id != base.UserProfileApplicationProxy.Id)
			{
				continue;
			}
			foreach (SPContentDatabase contentDatabase in webApplication.ContentDatabases)
			{
				if (base.JobState.ShouldStop)
				{
					break;
				}
				WSSSyncUsageEntry wSSSyncUsageEntry = new WSSSyncUsageEntry();
				wSSSyncUsageEntry.SyncType = 1;
				wSSSyncUsageEntry.ImportStartTime = DateTime.UtcNow;
				SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder(contentDatabase.DatabaseConnectionString);
				wSSSyncUsageEntry.ServerName = sqlConnectionStringBuilder.DataSource;
				wSSSyncUsageEntry.DatabaseName = sqlConnectionStringBuilder.InitialCatalog;
				if (contentDatabase.IsReadOnly)
				{
					ULS.SendTraceTag(1714003u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Sweepsynch is skipping content database {0} because it is readonly", contentDatabase.Id);
					wSSSyncUsageEntry.AddMessage("WSSSweepSyncJob.Execute(): database is read only");
				}
				else
				{
					try
					{
						DoSweepSynch(contentDatabase, wSSSyncUsageEntry);
					}
					catch (Exception ex)
					{
						wSSSyncUsageEntry.AddMessage("WSSSweepSyncJob.Execute(): exception: {0}", ex.ToString());
						if (flag)
						{
							if (!(ex is UserProfileException) && !(ex is SqlException))
							{
								ULS.SendExceptionTag(791566u, ULSCat.msoulscat_SPS_UserProfiles, ex);
							}
							ULS.SendMappedEventTag(791567u, ULSEvent.eventSpsSweepSynchFailed, contentDatabase.Name, ex.Message);
							m_lastExceptionTime = DateTime.UtcNow;
						}
						ULS.SendTraceTag(791568u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Sweepsynch failed for content database {0}", contentDatabase.Name);
					}
				}
				wSSSyncUsageEntry.ImportEndTime = DateTime.UtcNow;
				SPUsageManager local = SPUsageManager.Local;
				if (local != null && local.LoggingEnabled)
				{
					local.LogUsage(wSSSyncUsageEntry);
				}
			}
		}
		m_log = null;
		m_cdbChanges = null;
	}

	private void DoSweepSynch(SPContentDatabase contentDatabase, WSSSyncUsageEntry usage)
	{
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = base.UserProfileApplicationProxy;
		if (userProfileApplicationProxy == null || userProfileApplicationProxy.AppStatus != SPObjectStatus.Online)
		{
			ULS.SendTraceTag(791569u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Aborting sweepsynch for content DB {0} due to null UserProfileApplicationProxy or non-online UserProfileApplication", contentDatabase.Id);
			return;
		}
		m_log = new Microsoft.Office.Server.UserProfiles.LogObj(Microsoft.Office.Server.UserProfiles.LogObj.ELogType.SweepLog, contentDatabase.WebApplication, contentDatabase, userProfileApplicationProxy.PerfmonInstanceHandle);
		if (base.JobState.ShouldStop)
		{
			return;
		}
		if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium))
		{
			ULS.SendTraceTag(791570u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}", m_log.FormattedLog("SweepSynch: performing synch for profiles"));
		}
		SPChangeToken sPChangeToken = null;
		try
		{
			sPChangeToken = contentDatabase.CurrentChangeToken;
		}
		catch (InvalidOperationException ex)
		{
			ULS.SendExceptionTag(791571u, ULSCat.msoulscat_SPS_UserProfiles, ex, "Aborting sweepsynch for content DB {0} due to exception constructing CDB change token.", contentDatabase.Id);
			return;
		}
		string lastSweepToken = GetLastSweepToken(contentDatabase);
		if (lastSweepToken != null)
		{
			m_cdbChanges = new Microsoft.Office.Server.UserProfiles.SynchChanges(m_log, contentDatabase, sPChangeToken);
			m_cdbChanges.EnsureChanges(lastSweepToken, bSweepSynch: true, base.UserProfileApplicationProxy.IgnoreIsActiveFlag);
			if (m_cdbChanges.ChangesValid && m_cdbChanges.UserSynchSites.Count > 0)
			{
				ProcessAllChanges(usage);
			}
		}
		if (string.IsNullOrEmpty(lastSweepToken) || !sPChangeToken.ToString().Equals(lastSweepToken))
		{
			WriteNextStartSweepToken(contentDatabase, sPChangeToken);
		}
	}

	private void ProcessAllChanges(WSSSyncUsageEntry usage)
	{
		SortedList<int, UserProfile> sortedList = new SortedList<int, UserProfile>();
		Dictionary<UserProfile, SPRegionalSettings> userRegionalSettingsCache = new Dictionary<UserProfile, SPRegionalSettings>();
		Dictionary<UserProfile, SPLanguageSettings> userLanguageSettingsCache = new Dictionary<UserProfile, SPLanguageSettings>();
		bool flag = SPServiceApplicationProxyUtilities.GetPartitionOptions(base.UserProfileApplicationProxy) == SPPartitionOptions.UniquePartitionPerSubscription;
		checked
		{
			foreach (Guid userSynchSite in m_cdbChanges.UserSynchSites)
			{
				try
				{
					m_cdbChanges.ChangesForSite(userSynchSite, out var changesUser, out var _);
					using SPSite sPSite = new SPSite(userSynchSite);
					if (sPSite.IsReadLocked || sPSite.WriteLocked)
					{
						if (usage != null)
						{
							usage.NumSitesSkipped++;
						}
						ULS.SendTraceTag(2471108u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_log.FormattedLog(sPSite, "ProfSynch: skipping site ID {0} due to read or write lock.", userSynchSite));
						continue;
					}
					if (!flag)
					{
						goto IL_01eb;
					}
					SPServiceContext context = SPServiceContext.GetContext(sPSite);
					Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(context);
					Guid guid = rawPartitionID;
					if (guid == SPServiceApplicationUtilities.DefaultPartitionId)
					{
						ULS.SendTraceTag(2447440u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_log.FormattedLog("SweepSynch: skipping profiles for site {0} with default partition.", sPSite.ID));
						if (usage != null)
						{
							usage.NumSitesSkipped++;
						}
						continue;
					}
					if (base.UserProfileApplicationProxy.DoesTenantExist(guid))
					{
						goto IL_01eb;
					}
					if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium))
					{
						ULS.SendTraceTag(2155785u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_log.FormattedLog("SweepSynch: skipping profiles for site {0} with partition {1} not in the profile store.", sPSite.ID, guid));
					}
					if (usage != null)
					{
						usage.NumSitesSkipped++;
					}
					goto end_IL_005b;
					IL_01eb:
					sortedList.Clear();
					ProcessChangesForSite(sPSite, changesUser, sortedList);
					Microsoft.Office.Server.UserProfiles.ProfileCopier profileCopier = new Microsoft.Office.Server.UserProfiles.ProfileCopier(m_log, Microsoft.Office.Server.UserProfiles.SyncType.WssSync | Microsoft.Office.Server.UserProfiles.SyncType.LanguageAndRegion);
					profileCopier.Copy(sPSite, sortedList, null, base.UserProfileApplicationProxy, usage, userRegionalSettingsCache, userLanguageSettingsCache);
					if (usage != null)
					{
						usage.NumSitesProcessed++;
					}
					end_IL_005b:;
				}
				catch (FileNotFoundException)
				{
					ULS.SendTraceTag(2380963u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_log.FormattedLog("Site was found in change log that does not exist: {0}", userSynchSite));
					if (usage != null)
					{
						usage.NumSitesFailed++;
					}
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(791572u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", m_log.FormattedLog("Failed to process change in change log: {0}", ex2.ToString()));
					if (usage != null)
					{
						usage.NumSitesFailed++;
					}
				}
			}
		}
	}

	private void ProcessChangesForSite(SPSite site, List<SPChange> changesUser, SortedList<int, UserProfile> profiles)
	{
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.GetContext(site));
		bool flag = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.UserProfileUPNRenaming, userProfileManager.PartitionID);
		foreach (SPChangeUser item in changesUser)
		{
			try
			{
				SPUserCollection siteUsers = site.RootWeb.SiteUsers;
				SPUser realUser = Microsoft.Office.Server.UserProfiles.UserSynchronizer.GetRealUser(siteUsers, item.Id);
				if (realUser == null)
				{
					if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
					{
						ULS.SendTraceTag(791573u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}", m_log.FormattedLog("Bad user ID {0} found in sweep, ignoring because we assume user is deleted.", item.Id));
					}
					continue;
				}
				UserProfile userProfile = null;
				try
				{
					if (!flag)
					{
						userProfile = userProfileManager.GetUserProfile(realUser.LoginName);
					}
					else
					{
						byte[] upaSidForWssUser = Microsoft.Office.Server.UserProfiles.Helpers.GetUpaSidForWssUser(realUser);
						userProfile = userProfileManager.GetUserProfile(upaSidForWssUser);
					}
				}
				catch (UserNotFoundException)
				{
					goto end_IL_0037;
				}
				if (userProfile != null)
				{
					profiles.Add(item.Id, userProfile);
				}
				end_IL_0037:;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(791574u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", m_log.FormattedLog("Failed to process change in change log: {0}", ex2.ToString()));
			}
		}
	}
}
