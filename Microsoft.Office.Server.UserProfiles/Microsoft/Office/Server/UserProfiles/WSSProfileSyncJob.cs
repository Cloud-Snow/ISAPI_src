using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[Guid("C616112C-A9EB-4628-86C0-49F3215AD8FF")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class WSSProfileSyncJob : Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob
{
	[Persisted]
	private string[] m_ExcludedAccountsRegex;

	public override string JobDisplayName => StringResourceManager.GetString("Job_NormalSync_Title");

	public override string JobDescription => StringResourceManager.GetString("Job_NormalSync_Desc");

	public override SPSchedule DefaultSchedule => new SPHourlySchedule();

	public string[] ExcludedAccountsRegex
	{
		get
		{
			return m_ExcludedAccountsRegex;
		}
		set
		{
			m_ExcludedAccountsRegex = value;
		}
	}

	public WSSProfileSyncJob()
	{
	}

	internal WSSProfileSyncJob(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy)
		: base(proxy, "ProfSync")
	{
	}

	public override void Execute()
	{
		VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
		IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.WssSyncPerDBTimerJob, new KeyValuePair<string, string>[0]);
		if (expFeature.Enabled)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfSynch: WssSyncPerDBTimerJob flight is enabled, skipping.");
			return;
		}
		uint startTag = TaggingUtilities.ReserveTag(6161668u);
		uint successTag = TaggingUtilities.ReserveTag(6161669u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6161670u);
		string scenarioName = "WSSSync_WSSProfileSyncJob_Execute";
		Dictionary<Guid, string> dictionary = new Dictionary<Guid, string>();
		Dictionary<Guid, string> dictionary2 = new Dictionary<Guid, string>();
		Dictionary<string, object> dictionary3 = new Dictionary<string, object>();
		bool flag = false;
		foreach (SPWebApplication webApplication in SPFarm.Local.Services.GetValue<SPWebService>(string.Empty).WebApplications)
		{
			SPRunningJobCollection runningJobs = webApplication.RunningJobs;
			foreach (SPRunningJob item in runningJobs)
			{
				if (item.JobDefinition is Microsoft.Office.Server.UserProfiles.WSSProfilePerDbSyncJob)
				{
					ULS.SendTraceTag(8736928u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfSynch: per-DB sync job is running, skipping");
					return;
				}
			}
		}
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary3);
		ULS.SendTraceTag(1869115494u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ProfSynch: " + StringResourceManager.GetString("WSSProfileSync_Execute"));
		List<SPContentDatabase> list = new List<SPContentDatabase>();
		foreach (SPWebApplication webApplication2 in SPFarm.Local.Services.GetValue<SPWebService>(string.Empty).WebApplications)
		{
			if (base.JobState.ShouldStop)
			{
				break;
			}
			if (Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.ExcludedWebApplications.Contains(webApplication2.Id))
			{
				continue;
			}
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(webApplication2);
			if (proxy == null || proxy.Id != base.UserProfileApplicationProxy.Id)
			{
				continue;
			}
			foreach (SPContentDatabase contentDatabase in webApplication2.ContentDatabases)
			{
				list.Add(contentDatabase);
			}
		}
		Microsoft.Office.Server.UserProfiles.WSSProfileSyncUtility.GenerateSyncStatistics(list);
		if ((base.HistoryEntries != null && base.HistoryEntries.Count() > 0 && base.HistoryEntries.First().Status != SPRunningJobStatus.Succeeded) || Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.WssSyncSortDBListByLastSyncTime))
		{
			try
			{
				ULS.SendTraceTag(2404374u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfSynch: reordering content databases by their last synchronization time because the job didn't finish on the last attempt.");
				list = list.OrderBy((SPContentDatabase x) => x.LastProfileSyncTime).ToList();
				Microsoft.Office.Server.UserProfiles.WSSProfileSyncUtility.RaiseAlertIfDBsOutOfSync(base.UserProfileApplicationProxy, list);
			}
			catch (Exception ex)
			{
				flag = true;
				dictionary3.Add("FailedDBReorder", ex.Message);
				ULS.SendTraceTag(2404375u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "ProfSynch: Could not reorder databases by their last synced time: {0}", new object[1] { ex.ToString() }));
			}
		}
		foreach (SPContentDatabase item2 in list)
		{
			if (base.JobState.ShouldStop)
			{
				break;
			}
			WSSSyncUsageEntry wSSSyncUsageEntry = new WSSSyncUsageEntry();
			wSSSyncUsageEntry.SyncType = 0;
			wSSSyncUsageEntry.ImportStartTime = DateTime.UtcNow;
			SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder(item2.DatabaseConnectionString);
			wSSSyncUsageEntry.ServerName = sqlConnectionStringBuilder.DataSource;
			wSSSyncUsageEntry.DatabaseName = sqlConnectionStringBuilder.InitialCatalog;
			if (item2.IsReadOnly)
			{
				dictionary.Add(item2.Id, string.Format(CultureInfo.InvariantCulture, "Database Id:{0} Database Name:{1} is read only ", new object[2] { item2.Id, item2.Name }));
				ULS.SendTraceTag(1713999u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfSynch: Skipping content database {0} because it is read only.", item2.Id);
				wSSSyncUsageEntry.AddMessage("WSSProfileSyncJob.Execute(): database is read only");
			}
			else
			{
				try
				{
					ULS.SendTraceTag(1869116002u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ProfSynch: " + StringResourceManager.GetString("WSSProfileSync_WebAppContentDBInfo"), item2.WebApplication.Id.ToString(), item2.Id);
					Microsoft.Office.Server.UserProfiles.ContentDBSynchronizer contentDBSynchronizer = new Microsoft.Office.Server.UserProfiles.ContentDBSynchronizer(Microsoft.Office.Server.UserProfiles.LogObj.ELogType.SyncLog, item2, base.JobState, Microsoft.Office.Server.UserProfiles.SyncType.WssSync, wSSSyncUsageEntry, m_ExcludedAccountsRegex);
					ULS.SendWatsonOnExceptionTag(1869117027u, ULSCat.msoulscat_SPS_UserProfiles, StringResourceManager.GetString("WSSProfileSync_FailInSynchContentDB"), fRethrowException: true, contentDBSynchronizer.SynchContentDB, null, null);
					ULS.SendTraceTag(1869117028u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ProfSynch: " + StringResourceManager.GetString("WSSProfileSync_Finished"));
				}
				catch (Exception ex2)
				{
					dictionary2.Add(item2.Id, string.Format(CultureInfo.InvariantCulture, "Content DB ID: {0} Name: {1} failed to sync with expception {2} ", new object[3] { item2.Id, item2.Name, ex2.Message }));
					string text = null;
					try
					{
						wSSSyncUsageEntry.AddMessage("WSSProfileSyncJob.Execute(): exception: {0}", ex2.ToString());
						text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("WSSProfileSync_FailedWithInfo"), new object[2]
						{
							item2.WebApplication.Id,
							item2.Id
						});
					}
					catch
					{
						text = StringResourceManager.GetString("WSSProfileSync_FailedWithNoInfo");
					}
					ULSEvent.eventSpsContentDBSynchFailed.Send(text, ex2.ToString());
				}
			}
			wSSSyncUsageEntry.ImportEndTime = DateTime.UtcNow;
			SPUsageManager local = SPUsageManager.Local;
			if (local != null && local.LoggingEnabled)
			{
				local.LogUsage(wSSSyncUsageEntry);
			}
		}
		if (dictionary.Count > 0)
		{
			flag = true;
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.AppendLine(string.Format(CultureInfo.InvariantCulture, "{0} Read Only Databases ", new object[1] { dictionary.Count }));
			foreach (KeyValuePair<Guid, string> item3 in dictionary)
			{
				stringBuilder.AppendLine(item3.Value);
			}
			dictionary3.Add("ReadOnlyDBs", stringBuilder.ToString());
			ULS.SendTraceTag(6161671u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, stringBuilder.ToString());
		}
		if (dictionary2.Count > 0)
		{
			flag = true;
			StringBuilder stringBuilder2 = new StringBuilder();
			stringBuilder2.AppendLine(string.Format(CultureInfo.InvariantCulture, "{0} Failed Databases", new object[1] { dictionary2.Count }));
			foreach (KeyValuePair<Guid, string> item4 in dictionary2)
			{
				stringBuilder2.AppendLine(item4.Value);
			}
			dictionary3.Add("FailedDBs", stringBuilder2.ToString());
			ULS.SendTraceTag(6161672u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, stringBuilder2.ToString());
		}
		if (flag)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6161673u), "WSSSync_WSSProfileSyncJob_Execute had Unxpected Failure(s)", dictionary3);
		}
		else
		{
			sPReliabilityMonitor.Success(dictionary3);
		}
	}
}
