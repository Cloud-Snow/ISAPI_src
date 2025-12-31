using System;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration.Usage;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Implements a timer service to support the use of timer jobs.</summary>
[Guid("02BC7B96-F467-4687-A220-53EB98A40F1D")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPTimerService : SPWindowsService
{
	[Persisted]
	private string m_InitialSweepSchedule = "every 5 minutes between 0 and 59";

	[Persisted]
	private string m_SweepSchedule = "hourly between 0 and 59";

	[Persisted]
	private string m_LockRefreshSchedule = "every 15 minutes";

	[Persisted]
	private int m_LockTimeout = 20;

	[Persisted]
	private uint m_recycleWarningMinutes = 10u;

	/// <summary>The user-friendly name used to describe the object type in the administration user interface.</summary>
	/// <returns>Returns a string specifying the user-friendly name for the new timer service.</returns>
	public override string TypeName => SPResource.GetString("WssTimerServiceInstanceTypeName");

	public override string Description => SPResource.GetString("WssTimerServiceDescription");

	public override bool SystemService => true;

	/// <summary>Gets or sets an <see cref="T:Microsoft.SharePoint.SPSchedule" /> instance that specifies the sweep schedule for new timer service when first instantiated.</summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.SPSchedule" /> instance representing the initial sweep schedule for the new timer service. The default value is every five minutes between zero and 59 minutes.</returns>
	[Obsolete("The InitialSweepSchedule setting is no longer used.", false)]
	public SPSchedule InitialSweepSchedule
	{
		get
		{
			return SPSchedule.FromString(m_InitialSweepSchedule);
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException();
			}
			m_InitialSweepSchedule = value.ToString();
		}
	}

	/// <summary>Gets or sets an <see cref="T:Microsoft.SharePoint.SPSchedule" /> instance that specifies the sweep schedule for the timer service. </summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.SPSchedule" /> instance representing the sweep schedule for the new timer service. The default is hourly.</returns>
	public SPSchedule SweepSchedule
	{
		get
		{
			return SPSchedule.FromString(m_SweepSchedule);
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException();
			}
			m_SweepSchedule = value.ToString();
		}
	}

	/// <summary>Gets or sets an <see cref="T:Microsoft.SharePoint.SPSchedule" /> instance that specifies the timing for the lock refresh.</summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.SPSchedule" /> instance representing the schedule for the lock refresh. The default is every 15 minutes.</returns>
	public SPSchedule LockRefreshSchedule
	{
		get
		{
			return SPSchedule.FromString(m_LockRefreshSchedule);
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException();
			}
			m_LockRefreshSchedule = value.ToString();
		}
	}

	/// <summary>Gets or sets an integer value that specifies the amount of time in which a service lock times out.</summary>
	/// <returns>Returns an integer specifying the number of minutes until a service lock times out. The default is 20 minutes.</returns>
	public int LockTimeout
	{
		get
		{
			return m_LockTimeout;
		}
		set
		{
			m_LockTimeout = value;
		}
	}

	public uint RecycleWarningMinutes
	{
		get
		{
			return m_recycleWarningMinutes;
		}
		set
		{
			m_recycleWarningMinutes = value;
		}
	}

	/// <summary>Instantiates a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPTimerService" /> class and provides parameters to provide the service name and identify the server farm on which the new service is created.</summary>
	/// <param name="name">The name of the new timer service.</param>
	/// <param name="farm">The server farm on which the new timer service is created. This is an <see cref="T:Microsoft.SharePoint.Administration.SPFarm" /> object instance.</param>
	public SPTimerService(string name, SPFarm farm)
		: base(name, farm)
	{
		SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
		SPProcessIdentity processIdentity = base.ProcessIdentity;
		if (local != null)
		{
			SPApplicationPool applicationPool = local.ApplicationPool;
			processIdentity.Username = applicationPool.Username;
			processIdentity.CurrentIdentityType = applicationPool.CurrentIdentityType;
		}
		else
		{
			processIdentity.CurrentIdentityType = IdentityType.NetworkService;
			processIdentity.Username = null;
		}
		base.ProcessIdentity.IsCredentialUpdateEnabled = false;
		base.ProcessIdentity.IsCredentialDeploymentEnabled = false;
	}

	/// <summary>Instantiates a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPTimerService" /> class.</summary>
	public SPTimerService()
	{
	}

	public void EnsureDefaultJobs()
	{
		SPConfigurationRefreshJobDefinition sPConfigurationRefreshJobDefinition = base.JobDefinitions.GetValue(typeof(SPConfigurationRefreshJobDefinition), "job-config-refresh") as SPConfigurationRefreshJobDefinition;
		if (sPConfigurationRefreshJobDefinition == null)
		{
			sPConfigurationRefreshJobDefinition = new SPConfigurationRefreshJobDefinition("job-config-refresh", this);
			sPConfigurationRefreshJobDefinition.Schedule = SPSchedule.FromString("every 15 seconds");
			sPConfigurationRefreshJobDefinition.Flags = 10;
			sPConfigurationRefreshJobDefinition.Update();
		}
		else if ((sPConfigurationRefreshJobDefinition.Flags & 8) == 0)
		{
			sPConfigurationRefreshJobDefinition.Flags |= 8;
			sPConfigurationRefreshJobDefinition.Update();
		}
		if (base.JobDefinitions.GetValue(typeof(SPSiteLookupRefreshJobDefinition), "job-sitelookup-refresh") == null)
		{
			SPSiteLookupRefreshJobDefinition sPSiteLookupRefreshJobDefinition = new SPSiteLookupRefreshJobDefinition("job-sitelookup-refresh", this);
			sPSiteLookupRefreshJobDefinition.Schedule = SPSchedule.FromString("every 1 minutes");
			sPSiteLookupRefreshJobDefinition.Update();
		}
		if (base.JobDefinitions.GetValue(typeof(SPExtensionMapRefreshJobDefinition), "job-extensionmap-refresh") == null)
		{
			SPExtensionMapRefreshJobDefinition sPExtensionMapRefreshJobDefinition = new SPExtensionMapRefreshJobDefinition("job-extensionmap-refresh", this);
			sPExtensionMapRefreshJobDefinition.Schedule = SPSchedule.FromString("every 1 minutes");
			sPExtensionMapRefreshJobDefinition.Update();
		}
		if (base.JobDefinitions.GetValue(typeof(SPSqmTimerJobDefinition), "job-ceip-datacollection") == null)
		{
			SPSqmTimerJobDefinition sPSqmTimerJobDefinition = new SPSqmTimerJobDefinition("job-ceip-datacollection", this);
			sPSqmTimerJobDefinition.Schedule = SPSchedule.FromString("daily between 04:31:00 and 04:33:00");
			sPSqmTimerJobDefinition.Update();
		}
		if (base.JobDefinitions.GetValue(typeof(SPDeleteJobHistoryJobDefinition), "job-delete-job-history") == null)
		{
			SPDeleteJobHistoryJobDefinition sPDeleteJobHistoryJobDefinition = new SPDeleteJobHistoryJobDefinition("job-delete-job-history", this);
			sPDeleteJobHistoryJobDefinition.Schedule = SPSchedule.FromString("daily between 04:41:00 and 04:43:00");
			sPDeleteJobHistoryJobDefinition.Update();
		}
		if (base.JobDefinitions.GetValue(typeof(SPPasswordManagementJobDefinition), "job-password-management") == null)
		{
			SPPasswordManagementJobDefinition sPPasswordManagementJobDefinition = new SPPasswordManagementJobDefinition("job-password-management", this);
			sPPasswordManagementJobDefinition.Schedule = SPSchedule.FromString("daily between 00:31:00 and 00:33:00");
			sPPasswordManagementJobDefinition.Update();
		}
		if (base.JobDefinitions.GetValue(typeof(SPAppInstallationJobDefinition), "job-app-installation") == null)
		{
			SPAppInstallationJobDefinition sPAppInstallationJobDefinition = new SPAppInstallationJobDefinition(this, "job-app-installation");
			sPAppInstallationJobDefinition.Schedule = SPSchedule.FromString("every 5 minutes");
			sPAppInstallationJobDefinition.Update();
		}
		if (base.JobDefinitions.GetValue(typeof(SPAppStatisticsProviderJobDefinition), SPAppStatisticsProviderJobDefinition.DefaultName) == null)
		{
			SPAppStatisticsProviderJobDefinition sPAppStatisticsProviderJobDefinition = new SPAppStatisticsProviderJobDefinition(this);
			sPAppStatisticsProviderJobDefinition.Update();
		}
		if (base.JobDefinitions.GetValue(typeof(SPAutoHostedAppInstanceCounterJobDefinition), "job-autohosted-appinstance-counter") == null)
		{
			SPAutoHostedAppInstanceCounterJobDefinition sPAutoHostedAppInstanceCounterJobDefinition = new SPAutoHostedAppInstanceCounterJobDefinition(this, "job-autohosted-appinstance-counter");
			sPAutoHostedAppInstanceCounterJobDefinition.Schedule = SPSchedule.FromString("weekly at sun 05:00:00");
			sPAutoHostedAppInstanceCounterJobDefinition.Update();
		}
		if (base.JobDefinitions.GetValue(typeof(SPProductVersionJobDefinition), SPProductVersionJobDefinition.RegularName) == null)
		{
			SPProductVersionJobDefinition sPProductVersionJobDefinition = new SPProductVersionJobDefinition(base.Farm);
			sPProductVersionJobDefinition.Update();
		}
		SPTimerRecycleJobDefinition sPTimerRecycleJobDefinition = base.JobDefinitions.GetValue(typeof(SPTimerRecycleJobDefinition), "job-timer-recycle") as SPTimerRecycleJobDefinition;
		if (sPTimerRecycleJobDefinition == null)
		{
			sPTimerRecycleJobDefinition = new SPTimerRecycleJobDefinition(this);
			sPTimerRecycleJobDefinition.Schedule = SPSchedule.FromString("daily at 06:00:00");
			sPTimerRecycleJobDefinition.Update();
		}
		else if ((sPTimerRecycleJobDefinition.Flags & 0x20) == 0)
		{
			sPTimerRecycleJobDefinition.Flags |= 32;
			sPTimerRecycleJobDefinition.Update(ensure: true);
		}
		SPDatabaseLocksJobDefinition sPDatabaseLocksJobDefinition = base.JobDefinitions.GetValue(typeof(SPDatabaseLocksJobDefinition), "job-timer-locks") as SPDatabaseLocksJobDefinition;
		if (sPDatabaseLocksJobDefinition == null)
		{
			sPDatabaseLocksJobDefinition = new SPDatabaseLocksJobDefinition(this);
			sPDatabaseLocksJobDefinition.Update(ensure: true);
		}
		if (base.JobDefinitions.GetValue(typeof(SPAppStateQueryJobDefinition), "job-spapp-statequery") == null)
		{
			SPAppStateQueryJobDefinition sPAppStateQueryJobDefinition = new SPAppStateQueryJobDefinition("job-spapp-statequery");
			sPAppStateQueryJobDefinition.Schedule = SPSchedule.FromString("hourly between 0 and 59");
			sPAppStateQueryJobDefinition.Update(ensure: true);
		}
		if (base.JobDefinitions.GetValue(typeof(SPInternalAppStateQueryJobDefinition), "job-internalspapp-statequery") == null)
		{
			SPInternalAppStateQueryJobDefinition sPInternalAppStateQueryJobDefinition = new SPInternalAppStateQueryJobDefinition("job-internalspapp-statequery");
			sPInternalAppStateQueryJobDefinition.Schedule = SPSchedule.FromString("hourly between 0 and 59");
			sPInternalAppStateQueryJobDefinition.Update(ensure: true);
		}
		if (base.JobDefinitions.GetValue(typeof(SPOIncidentsDetectionJob), "job-spo-incident-detection") == null)
		{
			string value = base.Farm.InitializationSettings.GetValue<string>("Deployment_TargetEnvironment");
			if (!string.IsNullOrEmpty(value) && (value.Equals("DataCenter", StringComparison.OrdinalIgnoreCase) || value.Equals("DevBox", StringComparison.OrdinalIgnoreCase)))
			{
				SPOIncidentsDetectionJob sPOIncidentsDetectionJob = new SPOIncidentsDetectionJob(this);
				sPOIncidentsDetectionJob.Update(ensure: true);
				ULS.SendTraceTag(5247377u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Creating the SPOIncidentsDetection Job.");
			}
			else
			{
				ULS.SendTraceTag(5247378u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Ignoring creation of the SPOIncidentsDetection job in this environment - {0}", value);
			}
		}
		if (base.JobDefinitions.GetValue(typeof(SPDatabaseWaitStatisticsJobDefinition), "job-usage-database-wait-statistics") == null)
		{
			SPDatabaseWaitStatisticsJobDefinition sPDatabaseWaitStatisticsJobDefinition = new SPDatabaseWaitStatisticsJobDefinition(this);
			sPDatabaseWaitStatisticsJobDefinition.Update();
		}
		EnsureDefaultOverrideJobs();
	}

	private void EnsureDefaultOverrideJobs()
	{
		string[] array = base.Farm.InitializationSettings.GetValueOrDefault("TimerServiceJobOverrideAssemblies", string.Empty).Split(";".ToCharArray(), StringSplitOptions.RemoveEmptyEntries);
		string[] array2 = array;
		foreach (string text in array2)
		{
			try
			{
				Assembly assembly = Assembly.Load(text);
				Type[] types = assembly.GetTypes();
				foreach (Type type in types)
				{
					if (!type.IsSubclassOf(typeof(SPJobDefinition)) || type.IsAbstract)
					{
						continue;
					}
					bool flag = false;
					foreach (SPJobDefinition jobDefinition in base.JobDefinitions)
					{
						if (type == jobDefinition.GetType())
						{
							flag = true;
							break;
						}
					}
					if (!flag)
					{
						Type[] types2 = new Type[1] { GetType() };
						ConstructorInfo constructor = type.GetConstructor(BindingFlags.Instance | BindingFlags.NonPublic, null, types2, null);
						if (!(constructor == null))
						{
							object[] parameters = new object[1] { this };
							SPJobDefinition sPJobDefinition = constructor.Invoke(parameters) as SPJobDefinition;
							sPJobDefinition.Update();
						}
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6358164u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Unexpected, "The override timer service job assembly [{0}] contained in unattend.txt could not be loaded: {1}", text, ex);
			}
		}
	}

	internal static void EnsureDefaultWebApplicationJobs(SPWebApplication webApplication)
	{
		if (webApplication == null)
		{
			throw new ArgumentNullException("webApplication");
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPImmediateAlertsJobDefinition), "job-immediate-alerts") == null)
		{
			SPImmediateAlertsJobDefinition sPImmediateAlertsJobDefinition = new SPImmediateAlertsJobDefinition("job-immediate-alerts", webApplication);
			sPImmediateAlertsJobDefinition.Schedule = SPSchedule.FromString("every 5 minutes between 0 and 59");
			sPImmediateAlertsJobDefinition.Update(ensure: true);
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPDeadSiteDeleteJobDefinition), "job-dead-site-delete") == null)
		{
			SPDeadSiteDeleteJobDefinition sPDeadSiteDeleteJobDefinition = new SPDeadSiteDeleteJobDefinition("job-dead-site-delete", webApplication);
			sPDeadSiteDeleteJobDefinition.Schedule = SPSchedule.FromString("weekly at sat 21:00:00");
			sPDeadSiteDeleteJobDefinition.IsDisabled = true;
			sPDeadSiteDeleteJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPDiskQuotaWarningJobDefinition), "job-diskquota-warning") == null)
		{
			SPDiskQuotaWarningJobDefinition sPDiskQuotaWarningJobDefinition = new SPDiskQuotaWarningJobDefinition("job-diskquota-warning", webApplication);
			sPDiskQuotaWarningJobDefinition.Schedule = SPSchedule.FromString("weekly at sat 22:00:00");
			sPDiskQuotaWarningJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPChangeLogJobDefinition), "job-change-log-expiration") == null)
		{
			SPChangeLogJobDefinition sPChangeLogJobDefinition = new SPChangeLogJobDefinition("job-change-log-expiration", webApplication);
			sPChangeLogJobDefinition.Schedule = SPSchedule.FromString("weekly at sat 23:00:00");
			sPChangeLogJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPRecycleBinCleanupJobDefinition), "job-recycle-bin-cleanup") == null)
		{
			SPRecycleBinCleanupJobDefinition sPRecycleBinCleanupJobDefinition = new SPRecycleBinCleanupJobDefinition("job-recycle-bin-cleanup", webApplication);
			sPRecycleBinCleanupJobDefinition.Schedule = SPSchedule.FromString("weekly at sun 00:00:00");
			sPRecycleBinCleanupJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPWorkflowAutoCleanJobDefinition), "job-workflow-autoclean") == null)
		{
			SPWorkflowAutoCleanJobDefinition sPWorkflowAutoCleanJobDefinition = new SPWorkflowAutoCleanJobDefinition("job-workflow-autoclean", webApplication);
			sPWorkflowAutoCleanJobDefinition.Schedule = SPSchedule.FromString("daily between 22:00:00 and 06:00:00");
			sPWorkflowAutoCleanJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPWorkflowFailOverJobDefinition), "job-workflow-failover") == null)
		{
			SPWorkflowFailOverJobDefinition sPWorkflowFailOverJobDefinition = new SPWorkflowFailOverJobDefinition("job-workflow-failover", webApplication);
			sPWorkflowFailOverJobDefinition.Schedule = SPSchedule.FromString("every 15 minutes between 0 and 59");
			sPWorkflowFailOverJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPWorkflowJobDefinition), "job-workflow") != null)
		{
			SPJobDefinition sPJobDefinition = (SPJobDefinition)webApplication.JobDefinitions.GetValue(typeof(SPWorkflowJobDefinition), "job-workflow");
			sPJobDefinition.Delete();
		}
		if (SPGlobal.IsSPO)
		{
			if (webApplication.JobDefinitions.GetValue(typeof(SPSiteInfoJobDefinition), "job-siteinfo") == null)
			{
				SPSiteInfoJobDefinition sPSiteInfoJobDefinition = new SPSiteInfoJobDefinition("job-siteinfo", webApplication);
				sPSiteInfoJobDefinition.Schedule = SPSchedule.FromString("daily between 22:00:00 and 06:00:00");
				sPSiteInfoJobDefinition.Update();
			}
			if (webApplication.JobDefinitions.GetValue(typeof(SPWebInfoJobDefinition), "job-webinfo") == null)
			{
				SPWebInfoJobDefinition sPWebInfoJobDefinition = new SPWebInfoJobDefinition("job-webinfo", webApplication);
				sPWebInfoJobDefinition.Schedule = SPSchedule.FromString("daily between 22:00:00 and 06:00:00");
				sPWebInfoJobDefinition.Update();
			}
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPSiteDeletionJobDefinition), "job-site-deletion") == null)
		{
			SPSiteDeletionJobDefinition sPSiteDeletionJobDefinition = new SPSiteDeletionJobDefinition("job-site-deletion", webApplication);
			sPSiteDeletionJobDefinition.Schedule = SPSchedule.FromString("hourly between 0 and 59");
			sPSiteDeletionJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPFixSiteStorageMetricsJobDefinition), "job-fix-site-storage-metrics") == null)
		{
			SPFixSiteStorageMetricsJobDefinition sPFixSiteStorageMetricsJobDefinition = new SPFixSiteStorageMetricsJobDefinition("job-fix-site-storage-metrics", webApplication);
			sPFixSiteStorageMetricsJobDefinition.Schedule = SPSchedule.FromString("hourly between 0 and 59");
			sPFixSiteStorageMetricsJobDefinition.FetchLimit = 25L;
			sPFixSiteStorageMetricsJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPRepairSiteJobDefinition), "job-repair-site") == null)
		{
			SPRepairSiteJobDefinition sPRepairSiteJobDefinition = new SPRepairSiteJobDefinition("job-repair-site", webApplication);
			sPRepairSiteJobDefinition.Schedule = SPSchedule.FromString("daily between 22:00:00 and 06:00:00");
			sPRepairSiteJobDefinition.Update();
		}
		IEnumerable<string> jobNames = SPMultiInstanceJobDBSelector<SPAntivirusScanningChangeJob>.GetJobNames("job-antivirus-scanchange", 1);
		foreach (string item in jobNames)
		{
			if (webApplication.JobDefinitions.GetValue<SPAntivirusScanningChangeJob>(item) == null)
			{
				SPAntivirusScanningChangeJob sPAntivirusScanningChangeJob = new SPAntivirusScanningChangeJob(item, webApplication);
				sPAntivirusScanningChangeJob.Schedule = SPSchedule.FromString("hourly between 0 and 59");
				sPAntivirusScanningChangeJob.IsDisabled = true;
				sPAntivirusScanningChangeJob.Update();
			}
		}
		if (webApplication.JobDefinitions.GetValue<SPAntivirusScanningFullJob>("job-antivirus-scanfull") == null)
		{
			SPAntivirusScanningFullJob sPAntivirusScanningFullJob = new SPAntivirusScanningFullJob("job-antivirus-scanfull", webApplication);
			sPAntivirusScanningFullJob.Schedule = SPSchedule.FromString("hourly between 0 and 59");
			sPAntivirusScanningFullJob.IsDisabled = true;
			sPAntivirusScanningFullJob.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPAuditLogTrimmingJobDefinition), "job-audit-log-trimming") == null)
		{
			SPAuditLogTrimmingJobDefinition sPAuditLogTrimmingJobDefinition = new SPAuditLogTrimmingJobDefinition("job-audit-log-trimming", webApplication);
			sPAuditLogTrimmingJobDefinition.Schedule = SPSchedule.FromString("monthly at 31 02:00:00");
			sPAuditLogTrimmingJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPSolutionResourceUsageLogJobDefinition), "job-solution-resource-usage-log") == null)
		{
			SPSolutionResourceUsageLogJobDefinition sPSolutionResourceUsageLogJobDefinition = new SPSolutionResourceUsageLogJobDefinition("job-solution-resource-usage-log", webApplication);
			sPSolutionResourceUsageLogJobDefinition.Schedule = SPSchedule.FromString("every 5 minutes between 0 and 59");
			sPSolutionResourceUsageLogJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPSolutionResourceUsageUpdateJobDefinition), "job-solution-resource-usage-update") == null)
		{
			SPSolutionResourceUsageUpdateJobDefinition sPSolutionResourceUsageUpdateJobDefinition = new SPSolutionResourceUsageUpdateJobDefinition("job-solution-resource-usage-update", webApplication);
			sPSolutionResourceUsageUpdateJobDefinition.Schedule = SPSchedule.FromString("every 15 minutes between 0 and 59");
			sPSolutionResourceUsageUpdateJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPSolutionDailyResourceUsageJobDefinition), "job-solution-daily-resource-usage") == null)
		{
			SPSolutionDailyResourceUsageJobDefinition sPSolutionDailyResourceUsageJobDefinition = new SPSolutionDailyResourceUsageJobDefinition("job-solution-daily-resource-usage", webApplication);
			sPSolutionDailyResourceUsageJobDefinition.Schedule = SPSchedule.FromString("daily between 22:00:00 and 06:00:00");
			sPSolutionDailyResourceUsageJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPUpgradeWorkItemJobDefinition), "job-upgrade-workitems") == null)
		{
			SPUpgradeWorkItemJobDefinition sPUpgradeWorkItemJobDefinition = new SPUpgradeWorkItemJobDefinition(webApplication);
			sPUpgradeWorkItemJobDefinition.Schedule = SPSchedule.FromString("daily between 22:30:00 and 23:00:00");
			sPUpgradeWorkItemJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPFileFragmentsTableCleanupJobDefinition), "job-filefragments-cleanup") == null)
		{
			SPFileFragmentsTableCleanupJobDefinition sPFileFragmentsTableCleanupJobDefinition = new SPFileFragmentsTableCleanupJobDefinition("job-filefragments-cleanup", webApplication);
			sPFileFragmentsTableCleanupJobDefinition.FetchLimit = 1000L;
			sPFileFragmentsTableCleanupJobDefinition.Schedule = SPSchedule.FromString("every 15 minutes between 0 and 59");
			sPFileFragmentsTableCleanupJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPStorageMetricsProcessingJobDefinition), "job-storage-metrics-processing") == null)
		{
			SPStorageMetricsProcessingJobDefinition sPStorageMetricsProcessingJobDefinition = new SPStorageMetricsProcessingJobDefinition("job-storage-metrics-processing", webApplication);
			sPStorageMetricsProcessingJobDefinition.Schedule = SPSchedule.FromString("every 5 minutes between 0 and 59");
			sPStorageMetricsProcessingJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPDeleteUpgradeEvalSiteJobDefinition), "job-delete-upgrade-eval-sites") == null)
		{
			SPDeleteUpgradeEvalSiteJobDefinition sPDeleteUpgradeEvalSiteJobDefinition = new SPDeleteUpgradeEvalSiteJobDefinition("job-delete-upgrade-eval-sites", webApplication);
			sPDeleteUpgradeEvalSiteJobDefinition.Schedule = SPSchedule.FromString("daily between 1:00:00 and 1:30:00");
			sPDeleteUpgradeEvalSiteJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPUpgradeSiteCollectionJobDefinition), "job-upgrade-sites") == null)
		{
			SPUpgradeSiteCollectionJobDefinition sPUpgradeSiteCollectionJobDefinition = new SPUpgradeSiteCollectionJobDefinition("job-upgrade-sites", 10, webApplication);
			sPUpgradeSiteCollectionJobDefinition.Schedule = SPSchedule.FromString("every 10 minutes between 0 and 59");
			sPUpgradeSiteCollectionJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPUpgradeSiteCollectionJobDefinition), "job-upgrade-sites-normal") == null)
		{
			SPUpgradeSiteCollectionJobDefinition sPUpgradeSiteCollectionJobDefinition2 = new SPUpgradeSiteCollectionJobDefinition("job-upgrade-sites-normal", 127, webApplication);
			sPUpgradeSiteCollectionJobDefinition2.Schedule = SPSchedule.FromString("hourly between 0 and 59");
			sPUpgradeSiteCollectionJobDefinition2.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPUpgradeSiteCollectionJobDefinition), "job-upgrade-sites-all") == null)
		{
			SPUpgradeSiteCollectionJobDefinition sPUpgradeSiteCollectionJobDefinition3 = new SPUpgradeSiteCollectionJobDefinition("job-upgrade-sites-all", byte.MaxValue, webApplication);
			sPUpgradeSiteCollectionJobDefinition3.Schedule = SPSchedule.FromString("daily between 00:00:00 and 02:00:00");
			sPUpgradeSiteCollectionJobDefinition3.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPOverQuotaNotificationJobDefinition), "job-quota-dailymessage") == null)
		{
			SPOverQuotaNotificationJobDefinition sPOverQuotaNotificationJobDefinition = new SPOverQuotaNotificationJobDefinition("job-quota-dailymessage", webApplication);
			sPOverQuotaNotificationJobDefinition.Schedule = SPSchedule.FromString("daily between 00:00:00 and 00:30:00");
			sPOverQuotaNotificationJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPOverQuotaSingleMessageJobDefinition), "job-quota-singlemessage") == null)
		{
			SPOverQuotaSingleMessageJobDefinition sPOverQuotaSingleMessageJobDefinition = new SPOverQuotaSingleMessageJobDefinition("job-quota-singlemessage", webApplication);
			sPOverQuotaSingleMessageJobDefinition.Schedule = SPSchedule.FromString("hourly between 0 and 59");
			sPOverQuotaSingleMessageJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPRequestMoreQuotaJobDefinition), "job-quota-requestmore") == null)
		{
			SPRequestMoreQuotaJobDefinition sPRequestMoreQuotaJobDefinition = new SPRequestMoreQuotaJobDefinition("job-quota-requestmore", webApplication);
			sPRequestMoreQuotaJobDefinition.Schedule = SPSchedule.FromString("every 30 minutes");
			sPRequestMoreQuotaJobDefinition.Update();
		}
		if (SPGlobal.IsSPO && webApplication.JobDefinitions.GetValue(typeof(SPDocumentListInfoSampleJobDefinition), "job-doclistinfo-fixedsample") == null)
		{
			SPDocumentListInfoSampleJobDefinition sPDocumentListInfoSampleJobDefinition = new SPDocumentListInfoSampleJobDefinition("job-doclistinfo-fixedsample", webApplication, SPDocumentListInfoSampleJobDefinition.SampleMethod.Fixed);
			sPDocumentListInfoSampleJobDefinition.Schedule = SPSchedule.FromString("weekly at fri 23:00:00");
			sPDocumentListInfoSampleJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPContentDatabaseManageAutoIndexesForLargeListsJobDefinition), "job-list-automatic-index-management") == null)
		{
			SPContentDatabaseManageAutoIndexesForLargeListsJobDefinition sPContentDatabaseManageAutoIndexesForLargeListsJobDefinition = new SPContentDatabaseManageAutoIndexesForLargeListsJobDefinition("job-list-automatic-index-management", webApplication);
			sPContentDatabaseManageAutoIndexesForLargeListsJobDefinition.Schedule = SPSchedule.FromString("daily between 00:00:00 and 00:30:00");
			sPContentDatabaseManageAutoIndexesForLargeListsJobDefinition.Update();
		}
		if (SPGlobal.IsSPO && webApplication.JobDefinitions.GetValue(typeof(SPDocumentListInfoSampleJobDefinition), "job-doclistinfo-randomsample") == null)
		{
			SPDocumentListInfoSampleJobDefinition sPDocumentListInfoSampleJobDefinition2 = new SPDocumentListInfoSampleJobDefinition("job-doclistinfo-randomsample", webApplication, SPDocumentListInfoSampleJobDefinition.SampleMethod.Random);
			sPDocumentListInfoSampleJobDefinition2.Schedule = SPSchedule.FromString("weekly at sat 23:00:00");
			sPDocumentListInfoSampleJobDefinition2.IsDisabled = true;
			sPDocumentListInfoSampleJobDefinition2.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPSiteMasterInvalidationJobDefinition), "job-site-master-invalidation") == null)
		{
			SPSiteMasterInvalidationJobDefinition sPSiteMasterInvalidationJobDefinition = new SPSiteMasterInvalidationJobDefinition("job-site-master-invalidation", webApplication);
			sPSiteMasterInvalidationJobDefinition.JobRunTime = 480;
			sPSiteMasterInvalidationJobDefinition.Schedule = SPSchedule.FromString("hourly between 0 and 59");
			sPSiteMasterInvalidationJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPFilePostProcessorJob), "job-file-post-processor") == null)
		{
			SPFilePostProcessorJob sPFilePostProcessorJob = new SPFilePostProcessorJob("job-file-post-processor", webApplication);
			sPFilePostProcessorJob.Schedule = SPSchedule.FromString("every 1 minutes between 0 and 59");
			sPFilePostProcessorJob.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPMigrationJobDefinition), "job-migration") == null)
		{
			SPMigrationJobDefinition sPMigrationJobDefinition = new SPMigrationJobDefinition("job-migration", webApplication);
			sPMigrationJobDefinition.Schedule = SPSchedule.FromString("every 1 minutes between 0 and 59");
			sPMigrationJobDefinition.Update();
		}
		if (webApplication.JobDefinitions.GetValue(typeof(SPDeferredAclApplicationJobDefinition), "job-deferred-acl-application") == null)
		{
			SPDeferredAclApplicationJobDefinition sPDeferredAclApplicationJobDefinition = new SPDeferredAclApplicationJobDefinition("job-deferred-acl-application", webApplication);
			sPDeferredAclApplicationJobDefinition.FetchLimit = 1000L;
			sPDeferredAclApplicationJobDefinition.Schedule = SPSchedule.FromString("every 1 minutes");
			sPDeferredAclApplicationJobDefinition.Update();
		}
		if (SPGlobal.IsSPO)
		{
			if (webApplication.JobDefinitions.GetValue(typeof(SPCreateUpgradeEvalSitesJobDefintion), "job-create-upgrade-eval-sites") == null)
			{
				SPCreateUpgradeEvalSitesJobDefintion sPCreateUpgradeEvalSitesJobDefintion = new SPCreateUpgradeEvalSitesJobDefintion("job-create-upgrade-eval-sites", webApplication);
				sPCreateUpgradeEvalSitesJobDefintion.Schedule = SPSchedule.FromString("daily between 1:00:00 and 1:30:00");
				sPCreateUpgradeEvalSitesJobDefintion.Update();
			}
			if (webApplication.JobDefinitions.GetValue(typeof(SPScheduleSiteCollectionUpgradeJobDefinition), "job-schedule-site-upgrade") == null)
			{
				SPScheduleSiteCollectionUpgradeJobDefinition sPScheduleSiteCollectionUpgradeJobDefinition = new SPScheduleSiteCollectionUpgradeJobDefinition("job-schedule-site-upgrade", webApplication);
				sPScheduleSiteCollectionUpgradeJobDefinition.Schedule = SPSchedule.FromString("daily between 22:00:00 and 23:59:00");
				sPScheduleSiteCollectionUpgradeJobDefinition.Update();
			}
			if (webApplication.JobDefinitions.GetValue(typeof(SPContentDatabasePostRegisterFixupJobDefinition), "job-post-register-fixup-contentdbs") == null)
			{
				SPContentDatabasePostRegisterFixupJobDefinition sPContentDatabasePostRegisterFixupJobDefinition = new SPContentDatabasePostRegisterFixupJobDefinition("job-post-register-fixup-contentdbs", webApplication);
				sPContentDatabasePostRegisterFixupJobDefinition.Schedule = SPSchedule.FromString("every 15 minutes between 0 and 59");
				sPContentDatabasePostRegisterFixupJobDefinition.Update();
			}
			if (webApplication.JobDefinitions.GetValue(typeof(SPGetManifestsJobDefinition), "job-get-manifests") == null)
			{
				SPGetManifestsJobDefinition sPGetManifestsJobDefinition = new SPGetManifestsJobDefinition("job-get-manifests");
				sPGetManifestsJobDefinition.Update(ensure: true);
			}
			if (webApplication.JobDefinitions.GetValue(typeof(SPQuotaRecalcJobDefinition), "job-quota-storageRecalc") == null)
			{
				SPQuotaRecalcJobDefinition sPQuotaRecalcJobDefinition = new SPQuotaRecalcJobDefinition("job-quota-storageRecalc", webApplication);
				sPQuotaRecalcJobDefinition.Schedule = SPSchedule.FromString("hourly between 0 and 59");
				sPQuotaRecalcJobDefinition.Update();
			}
			if (webApplication.JobDefinitions.GetValue(typeof(SPQuotaSubscriptionNotificationJobDefinition), "job-quota-subscription-notification") == null)
			{
				SPQuotaSubscriptionNotificationJobDefinition sPQuotaSubscriptionNotificationJobDefinition = new SPQuotaSubscriptionNotificationJobDefinition("job-quota-subscription-notification", webApplication);
				sPQuotaSubscriptionNotificationJobDefinition.Schedule = SPSchedule.FromString("hourly between 0 and 59");
				sPQuotaSubscriptionNotificationJobDefinition.Update();
			}
			if (webApplication.JobDefinitions.GetValue(typeof(SPQuotaCacheResetJobDefinition), "job-quota-cachereset") == null)
			{
				SPQuotaCacheResetJobDefinition sPQuotaCacheResetJobDefinition = new SPQuotaCacheResetJobDefinition("job-quota-cachereset", webApplication);
				sPQuotaCacheResetJobDefinition.Schedule = SPSchedule.FromString("every 1 minutes");
				sPQuotaCacheResetJobDefinition.Update();
			}
			string text = "job-duet-profilesync";
			UpdateJobByReflection(webApplication.JobDefinitions, text, "OBA.Server.Common.DuetRoleSyncWorkItemJobDefinition, OBA.Server.Common, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", new Type[2]
			{
				typeof(string),
				typeof(SPWebApplication)
			}, new object[2] { text, webApplication }, "hourly between 0 and 59");
			UpdateJobByReflection(webApplication.Farm.TimerService.JobDefinitions, "AccessServicesGeoDrTimerJob", "Microsoft.Office.Access.Services.SPO.Timers.AccessServicesGeoDrTimerJob, Microsoft.Office.Access.Services.SPO, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", new Type[1] { typeof(SPService) }, new object[1] { webApplication.Farm.TimerService });
			UpdateJobByReflection(webApplication.Farm.TimerService.JobDefinitions, "AccessServicesDatabaseServerCapacityUpdateTimerJob", "Microsoft.Office.Access.Services.SPO.Timers.AccessServicesDatabaseServerCapacityUpdateTimerJob, Microsoft.Office.Access.Services.SPO, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", new Type[1] { typeof(SPService) }, new object[1] { webApplication.Farm.TimerService });
			UpdateJobByReflection(webApplication.Farm.TimerService.JobDefinitions, "AccessServicesDatabaseStorageCleanupTimerJob", "Microsoft.Office.Access.Services.SPO.Timers.AccessServicesDatabaseStorageCleanupTimerJob, Microsoft.Office.Access.Services.SPO, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", new Type[1] { typeof(SPService) }, new object[1] { webApplication.Farm.TimerService });
			UpdateJobByReflection(webApplication.JobDefinitions, "AccessServicesColdStorageTimerJob", "Microsoft.Office.Access.Services.SPO.Timers.AccessServicesColdStorageTimerJob, Microsoft.Office.Access.Services.SPO, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", new Type[1] { typeof(SPWebApplication) }, new object[1] { webApplication });
			UpdateJobByReflection(webApplication.Farm.TimerService.JobDefinitions, "AccessServicesAppDetailsTimerJob", "Microsoft.Office.Access.Services.SPO.Timers.AccessServicesAppDetailsTimerJob, Microsoft.Office.Access.Services.SPO, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", new Type[1] { typeof(SPService) }, new object[1] { webApplication.Farm.TimerService });
			UpdateJobByReflection(webApplication.JobDefinitions, "AccessServicesOrphanAppDetectionTimerJob", "Microsoft.Office.Access.Services.SPO.Timers.AccessServicesOrphanAppDetectionTimerJob, Microsoft.Office.Access.Services.SPO, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", new Type[1] { typeof(SPWebApplication) }, new object[1] { webApplication });
			UpdateJobByReflection(webApplication.Farm.TimerService.JobDefinitions, "AccessServicesDatabaseCreationTimerJob", "Microsoft.Office.Access.Services.SPO.Timers.AccessServicesDatabaseCreationTimerJob, Microsoft.Office.Access.Services.SPO, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", new Type[1] { typeof(SPService) }, new object[1] { webApplication.Farm.TimerService });
			UpdateJobByReflection(webApplication.Farm.TimerService.JobDefinitions, "RefreshCachedGridManagerItems", "Microsoft.Online.SharePoint.Common.GridManagerSyncTimerJob, Microsoft.Online.SharePoint, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", new Type[1] { typeof(SPService) }, new object[1] { webApplication.Farm.TimerService }, "hourly between 0 and 59");
			string text2 = "job-cdnhealth";
			UpdateJobByReflection(webApplication.JobDefinitions, text2, "Microsoft.Online.SharePoint.Common.CdnHealthJobDefinition, Microsoft.Online.SharePoint, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", new Type[2]
			{
				typeof(string),
				typeof(SPWebApplication)
			}, new object[2] { text2, webApplication }, "every 5 minutes between 0 and 59");
			UpdateJobByReflection(webApplication.JobDefinitions, "import-profile-properties-job", "Microsoft.Office.Server.ImportProfileProperties.SPImportProfilePropertiesJobDefinition, Microsoft.Office.Server.ImportProfileProperties, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", new Type[1] { typeof(SPWebApplication) }, new object[1] { webApplication }, "hourly between 0 and 59");
			UpdateJobByReflection(webApplication.JobDefinitions, "AccessServicesTenantAppMoveTimerJob", "Microsoft.Office.Access.Services.SPO.Timers.AccessServicesTenantAppMoveTimerJob, Microsoft.Office.Access.Services.SPO, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", new Type[1] { typeof(SPWebApplication) }, new object[1] { webApplication });
			UpdateJobByReflection(webApplication.JobDefinitions, "AccessServicesTenantMoveTimerJob", "Microsoft.Office.Access.Services.SPO.Timers.AccessServicesTenantMoveTimerJob, Microsoft.Office.Access.Services.SPO, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", new Type[1] { typeof(SPWebApplication) }, new object[1] { webApplication });
			UpdateJobByReflection(webApplication.Farm.TimerService.JobDefinitions, "AccessServicesTenantAppMoveWorkitemUpdateTimerJob", "Microsoft.Office.Access.Services.SPO.Timers.AccessServicesTenantAppMoveWorkitemUpdateTimerJob, Microsoft.Office.Access.Services.SPO, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c", new Type[1] { typeof(SPService) }, new object[1] { webApplication.Farm.TimerService });
		}
	}

	internal static void UpdateJobByReflection(SPJobDefinitionCollection jobDefinitions, string jobName, string jobTypeName, Type[] ctorParamType, object[] ctorParam, string jobScheduleString = null)
	{
		Type type = Type.GetType(jobTypeName);
		if (type == null)
		{
			string strMessage = string.Format(CultureInfo.InvariantCulture, "Failed to get type \"{0}\"", new object[1] { jobTypeName });
			throw new SPException(strMessage);
		}
		if (jobDefinitions.GetValue(type, jobName) == null)
		{
			ConstructorInfo constructor = type.GetConstructor(ctorParamType);
			object obj = constructor.Invoke(ctorParam);
			if (jobScheduleString != null)
			{
				PropertyInfo property = type.GetProperty("Schedule");
				SPSchedule value = SPSchedule.FromString(jobScheduleString);
				property.SetValue(obj, value, null);
			}
			MethodInfo method = type.GetMethod("Update", new Type[0]);
			method.Invoke(obj, null);
		}
	}
}
