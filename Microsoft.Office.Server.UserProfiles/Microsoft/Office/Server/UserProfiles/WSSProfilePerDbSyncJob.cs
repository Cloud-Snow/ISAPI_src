using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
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

[Guid("35D3F1E5-71E6-4E71-AF37-613D9A177F3A")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class WSSProfilePerDbSyncJob : Microsoft.Office.Server.Administration.UserProfileContentDbJobDefinition
{
	internal const string JobName = "WSSProfilePerDbSyncJob";

	[Persisted]
	private string[] m_ExcludedAccountsRegex;

	public override string JobDisplayName => StringResourceManager.GetString("Job_PerDbNormalSync_Title");

	public override string JobDescription => StringResourceManager.GetString("Job_PerDbNormalSync_Desc");

	internal override SPSchedule DefaultSchedule
	{
		get
		{
			SPMinuteSchedule sPMinuteSchedule = new SPMinuteSchedule();
			sPMinuteSchedule.Interval = 5;
			return sPMinuteSchedule;
		}
	}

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

	public WSSProfilePerDbSyncJob()
	{
	}

	internal WSSProfilePerDbSyncJob(string name, SPWebApplication webApp)
		: base(name, webApp)
	{
	}

	public override void Execute()
	{
		VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
		IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.WssSyncPerDBTimerJob, new KeyValuePair<string, string>[0]);
		if (!expFeature.Enabled)
		{
			ULS.SendTraceTag(8736965u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfPerDbSynch[{0}]: WssSyncPerDBTimerJob flight is disabled, skipping.", base.ContentDatabase.Name);
			return;
		}
		SPRunningJobCollection runningJobs = SPFarm.Local.TimerService.RunningJobs;
		foreach (SPRunningJob item in runningJobs)
		{
			if (item.JobDefinition is Microsoft.Office.Server.UserProfiles.WSSProfileSyncJob)
			{
				ULS.SendTraceTag(8736966u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfPerDbSynch[{0}]: legacy Farm-wide sync job is running, skipping", base.ContentDatabase.Name);
				return;
			}
		}
		Microsoft.Office.Server.Administration.UserProfileApplication application = null;
		if (base.UserProfileApplicationProxy.TryGetUserProfileApplication(out application))
		{
			int maximumJobsPerFarm = int.MaxValue;
			DateTime lastProfileSyncTime = base.ContentDatabase.LastProfileSyncTime;
			if (DateTime.UtcNow.Subtract(lastProfileSyncTime).Days > application.DaysWorthOfEventsToKeep)
			{
				maximumJobsPerFarm = application.ConfigPropertyItems.MaximumWssPerDbSyncJobsIfNotUsingUPAChangeLog;
			}
			try
			{
				if (IsJobThrottled(application, application.ConfigPropertyItems.MaximumWssPerDbSyncJobsPerTimerServiceServer, application.ConfigPropertyItems.MaximumWssPerDbSyncJobsPerSQLServer, maximumJobsPerFarm))
				{
					return;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception thrown while checking for throttling: {0}", ex.ToString());
			}
		}
		uint startTag = TaggingUtilities.ReserveTag(8736967u);
		uint successTag = TaggingUtilities.ReserveTag(8736968u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(8736969u);
		string scenarioName = "WSSSync_WSSProfilePerDbSyncJob_Execute";
		bool flag = false;
		bool flag2 = false;
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		bool flag3 = false;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
		ULS.SendTraceTag(8736970u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ProfPerDbSynch[{0}]: " + StringResourceManager.GetString("WSSProfileSync_Execute"), base.ContentDatabase.Name);
		WSSSyncUsageEntry wSSSyncUsageEntry = new WSSSyncUsageEntry();
		wSSSyncUsageEntry.SyncType = 0;
		wSSSyncUsageEntry.ImportStartTime = DateTime.UtcNow;
		SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder(base.ContentDatabase.DatabaseConnectionString);
		wSSSyncUsageEntry.ServerName = sqlConnectionStringBuilder.DataSource;
		wSSSyncUsageEntry.DatabaseName = sqlConnectionStringBuilder.InitialCatalog;
		if (base.ContentDatabase.IsReadOnly)
		{
			flag = true;
			ULS.SendTraceTag(8736971u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfPerDbSynch[{0}]: Skipping because it is read only", base.ContentDatabase.Name);
			wSSSyncUsageEntry.AddMessage("WSSProfileSyncJob.Execute(): database is read only");
		}
		else
		{
			try
			{
				ULS.SendTraceTag(8736972u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ProfPerDbSynch: " + StringResourceManager.GetString("WSSProfileSync_WebAppContentDBInfo"), base.ContentDatabase.WebApplication.Id.ToString(), base.ContentDatabase.Id);
				Microsoft.Office.Server.UserProfiles.ContentDBSynchronizer contentDBSynchronizer = new Microsoft.Office.Server.UserProfiles.ContentDBSynchronizer(Microsoft.Office.Server.UserProfiles.LogObj.ELogType.SyncLog, base.ContentDatabase, base.JobState, Microsoft.Office.Server.UserProfiles.SyncType.WssSync, wSSSyncUsageEntry, m_ExcludedAccountsRegex);
				ULS.SendWatsonOnExceptionTag(8736973u, ULSCat.msoulscat_SPS_UserProfiles, StringResourceManager.GetString("WSSProfileSync_FailInSynchContentDB"), fRethrowException: true, contentDBSynchronizer.SynchContentDB, null, null);
				ULS.SendTraceTag(8736974u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ProfPerDbSynch: " + StringResourceManager.GetString("WSSProfileSync_Finished"));
			}
			catch (Exception ex2)
			{
				flag2 = true;
				string text = null;
				try
				{
					wSSSyncUsageEntry.AddMessage("WSSProfilePerDbSyncJob.Execute(): exception: {0}", ex2.ToString());
					text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("WSSProfileSync_FailedWithInfo"), new object[2]
					{
						base.ContentDatabase.WebApplication.Id,
						base.ContentDatabase.Id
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
		if (flag)
		{
			flag3 = true;
			dictionary.Add("ReadOnlyDB", base.ContentDatabase.Name);
		}
		if (flag2)
		{
			flag3 = true;
			dictionary.Add("FailedDB", base.ContentDatabase.Name);
		}
		if (flag3)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8736975u), "WSSSync_WSSProfilePerDbSyncJob_Execute had Unxpected Failure", dictionary);
		}
		else
		{
			sPReliabilityMonitor.Success(dictionary);
		}
	}

	protected override bool IsJobCountAgainstFarmLimit(Microsoft.Office.Server.Administration.UserProfileApplication upaApp, SPContentDatabase cdb)
	{
		if (DateTime.UtcNow.Subtract(base.ContentDatabase.LastProfileSyncTime).Days <= upaApp.DaysWorthOfEventsToKeep)
		{
			return false;
		}
		return true;
	}
}
