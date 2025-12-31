using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.InformationPolicy;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.Internal;

[Guid("B774CA02-4859-4fd6-8C32-8256C16D2BD4")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public sealed class PolicyUpdatesJobDefinition : SPAllSitesJobDefinition
{
	internal const string JobName = "PolicyUpdateProcessing";

	private const string LastRunKey = "dlc_PolicyUpdateLastRun";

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

	public override string DisplayName => Utility.GetResourceString(PolicyResourceManager.Ids.PolicyUpdatesJobTitle);

	public override string Description => Utility.GetResourceString(PolicyResourceManager.Ids.PolicyUpdatesJobDescription);

	public PolicyUpdatesJobDefinition()
	{
	}

	public PolicyUpdatesJobDefinition(SPWebApplication webApp)
		: base("PolicyUpdateProcessing", webApp)
	{
	}

	[Obsolete("Please use PolicyUpdatesJobDefinition(SPWebApplication).")]
	public PolicyUpdatesJobDefinition(string name, SPService service, SPServer server, SPJobLockType lockType)
	{
		throw new InvalidOperationException();
	}

	public override void Execute(SPContentDatabase contentDatabase, SPJobState jobState)
	{
		DateTime utcNow = DateTime.UtcNow;
		ULSEvent.eventDlcPolUpdProcessingStarted.Send();
		ULS.SendTraceTag(1634695795u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Policy update processing has started.");
		bool flag = false;
		try
		{
			int num = 0;
			num = PerfmonManager.PerfmonGetInstance(base.WebApplication.Id);
			if (num <= 0)
			{
				num = PerfmonManager.PerfmonInstanceCreate(base.WebApplication.Name, base.WebApplication.Id);
				flag = true;
			}
			ULS.PerfmonInstanceSet(num, PCID.DlcRecordsProcessed_Total, 0L);
			ULS.PerfmonInstanceSet(num, PCID.DlcRecordsProcessed_RawFraction, 0L);
			using (new SPMonitoredScope("Policy Updates Job"))
			{
				base.Execute(contentDatabase, jobState);
			}
		}
		finally
		{
			if (flag)
			{
				PerfmonManager.PerfmonInstanceClose(base.WebApplication.Id);
			}
		}
		DateTime utcNow2 = DateTime.UtcNow;
		ULSEvent.eventDlcPolUpdProcessingStopped.Send();
		ULS.SendTraceTag(1634695797u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Policy update processing has finished.\nTime Spent: {0}. Database: {1}.", utcNow2.Subtract(utcNow).ToString(), contentDatabase.Name);
	}

	public override void ProcessSite(SPSite siteToProcess, SPJobState jobState)
	{
		if (siteToProcess == null)
		{
			throw new ArgumentNullException("siteToProcess");
		}
		try
		{
			TimerJobUtility tju = new TimerJobUtility("PolicyUpdateProcessing", jobState);
			tju.DisableEventFiring = true;
			tju.ResumeGranularity = IterationGranularity.List;
			tju.CancellationGranularity = IterationGranularity.List;
			tju.ProcessSite(siteToProcess, delegate(SPSite site)
			{
				if (IntervalNoOp)
				{
					Utility.ProcessAtInterval("dlc_PolicyUpdateLastRun", site, JobInterval, delegate
					{
						Policy.ProcessChanges(tju, site);
						return !jobState.ShouldStop;
					});
				}
				else
				{
					Policy.ProcessChanges(tju, site);
				}
			});
		}
		catch (Exception ex)
		{
			ULSEvent.eventDlcPolUpdProcessingFailedSite_ss.Send(siteToProcess.Url, ex.ToString());
		}
	}
}
