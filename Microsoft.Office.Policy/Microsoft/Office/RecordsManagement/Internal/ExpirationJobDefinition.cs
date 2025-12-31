using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.PolicyFeatures;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.Internal;

[Guid("3D799696-B532-4FBB-A523-0200245FE43D")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public sealed class ExpirationJobDefinition : SPAllSitesJobDefinition
{
	internal const string JobName = "ExpirationProcessing";

	private const string LastRunKey = "dlc_ExpirationLastRun";

	private static PerfmonManager perfmonManager;

	private static object lockOjbect = new object();

	private TimeSpan? jobInterval;

	private bool? intervalNoOp;

	public override bool EnableBackup => true;

	private TimeSpan JobInterval
	{
		get
		{
			if (!jobInterval.HasValue)
			{
				jobInterval = Utility.GetIntervalTimeSpan(base.WebApplication, "dlc_LongComplianceJobInterval", 156);
			}
			return jobInterval.Value;
		}
	}

	private bool IntervalNoOp
	{
		get
		{
			if (!intervalNoOp.HasValue)
			{
				intervalNoOp = Utility.IsPolicyIntervalNoOpEnabled;
			}
			return intervalNoOp.Value;
		}
	}

	internal static PerfmonManager PerfmonManager
	{
		get
		{
			if (perfmonManager == null)
			{
				lock (lockOjbect)
				{
					if (perfmonManager == null)
					{
						perfmonManager = new PerfmonManager(POID.DLCInstance_Obj);
					}
				}
			}
			return perfmonManager;
		}
	}

	public override string DisplayName => Utility.GetResourceString(PolicyResourceManager.Ids.ExpirationRecurrentJobTitle);

	public override string Description => Utility.GetResourceString(PolicyResourceManager.Ids.ExpirationJobDescription);

	public ExpirationJobDefinition()
	{
	}

	public ExpirationJobDefinition(SPWebApplication webApp)
		: base("ExpirationProcessing", webApp)
	{
	}

	[Obsolete("Please use ExpirationJobDefinition(SPWebApplication).")]
	public ExpirationJobDefinition(string name, SPService service, SPServer server, SPJobLockType lockType)
	{
	}

	public override void Execute(SPContentDatabase contentDatabase, SPJobState jobState)
	{
		DateTime utcNow = DateTime.UtcNow;
		ULSEvent.eventDlcPolExpTimerJobStarted.Send();
		ULS.SendTraceTag(1634755683u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "{0}", "Expiration processing has started.");
		try
		{
			int instanceHandle = PerfmonManager.PerfmonInstanceCreate(base.WebApplication.Name, base.WebApplication.Id);
			ULS.PerfmonInstanceSet(instanceHandle, PCID.DlcRecordsExpired_Total, 0L);
			ULS.PerfmonInstanceSet(instanceHandle, PCID.DlcRecordsExpiredRate_RawFraction, 0L);
			using (new SPMonitoredScope("Expiration job duration"))
			{
				base.Execute(contentDatabase, jobState);
			}
		}
		finally
		{
			PerfmonManager.PerfmonInstanceClose(base.WebApplication.Id);
		}
		DateTime utcNow2 = DateTime.UtcNow;
		ULSEvent.eventDlcPolExpTimerJobStopped.Send();
		ULS.SendTraceTag(1634755685u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Expiration processing has finished.\nTime Spent: {0}. Database: {1}.", utcNow2.Subtract(utcNow).ToString(), contentDatabase.Name);
	}

	public override void ProcessSite(SPSite siteToProcess, SPJobState jobState)
	{
		if (siteToProcess == null)
		{
			throw new ArgumentNullException("siteToProcess");
		}
		try
		{
			TimerJobUtility tju = new TimerJobUtility("ExpirationProcessing", jobState);
			tju.CancellationGranularity = IterationGranularity.Item;
			tju.ResumeGranularity = IterationGranularity.List;
			tju.ProcessSite(siteToProcess, delegate(SPSite site)
			{
				if (IntervalNoOp)
				{
					Utility.ProcessAtInterval("dlc_ExpirationLastRun", site, JobInterval, delegate
					{
						ExpirationTask.RunInUnlockMode(site, tju);
						return !jobState.ShouldStop;
					});
				}
				else
				{
					ExpirationTask.RunInUnlockMode(site, tju);
				}
			});
		}
		catch (Exception ex)
		{
			ULSEvent.eventDlcPolExpTimerJobFailedSite_ss.Send(siteToProcess.Url, ex.ToString());
		}
	}

	[Obsolete("Use timer job OM/UI for determining whether the expiration job is running.")]
	public static bool FIsJobRunning()
	{
		return false;
	}
}
