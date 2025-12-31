using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Runtime.Remoting;
using System.Threading;
using Microsoft.SharePoint.AdministrationOperation;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

[Guid("276DDA0A-BBFB-40C1-BE93-D03B0A27707E")]
internal sealed class SPTimerRecycleJobDefinition : SPAdministrationServiceJobDefinition
{
	internal enum RecycleMode
	{
		None,
		Warning,
		Countdown
	}

	internal const string DefaultName = "job-timer-recycle";

	internal static object lockObject = new object();

	private static RecycleMode s_Mode = RecycleMode.None;

	internal static RecycleMode Mode
	{
		get
		{
			lock (lockObject)
			{
				return s_Mode;
			}
		}
		private set
		{
			lock (lockObject)
			{
				s_Mode = value;
			}
		}
	}

	public override string DisplayName => SPResource.GetString("TimerRecycleJobTitle");

	public SPTimerRecycleJobDefinition()
	{
	}

	internal SPTimerRecycleJobDefinition(SPTimerService timerService)
		: base("job-timer-recycle", timerService, null, SPJobLockType.None)
	{
		base.Flags |= 32;
		bool flag = SPServer.LocalServerRole == SPServerRole.SingleServer;
		if (flag)
		{
			ULS.SendTraceTag(7905493u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
		}
		base.IsDisabled = Microsoft.SharePoint.Utilities.SPUtilityInternal.GetLocalMachineRegistryValue(Microsoft.SharePoint.Utilities.SPUtilityInternal.VKEY_FPSEVer + "\\WSS", "DisableTimerRecycleUponCreation", flag ? 1 : 0) == 1;
	}

	public override void Execute(Guid targetInstanceId)
	{
		try
		{
			Process currentProcess = Process.GetCurrentProcess();
			if (DateTime.UtcNow.Subtract(currentProcess.StartTime).Minutes < 60)
			{
				ULS.SendTraceTag(7436320u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.Medium, "Skipping timer recycle since the process has been running less than 1 hour.");
				return;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7436321u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.Medium, "Exception checking process start time, continuing with timer service recycle. Exception: {0}", ex.ToString());
		}
		try
		{
			ULS.SendTraceTag(963016503u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.Verbose, "Setting flag to begin recycle warning");
			Mode = RecycleMode.Warning;
			SPJobStateManager.PauseAllJobs();
			int recycleWarningMinutes = (int)base.Farm.TimerService.RecycleWarningMinutes;
			Thread.Sleep(recycleWarningMinutes * 60 * 1000);
			ULS.SendTraceTag(963016504u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.Verbose, "Setting flag to begin recycle countdown");
			Mode = RecycleMode.Countdown;
			Thread.Sleep(30000);
			SPRunningJobCollection sPRunningJobCollection = new SPRunningJobCollection(SPServer.Local);
			List<string> list = new List<string>();
			foreach (SPRunningJob item in sPRunningJobCollection)
			{
				if (!(item.JobDefinitionId == base.Id) && !(item.JobDefinition is SPDiagnosticsPerformanceCounterProvider) && (item.Status == SPRunningJobStatus.Initialized || item.Status == SPRunningJobStatus.Pausing))
				{
					list.Add(item.JobDefinitionTitle);
				}
			}
			if (list.Count > 0)
			{
				string strMessage = SPResource.GetString("TimerCouldNotRecycle", string.Join(", ", list.ToArray()));
				throw new SPException(strMessage);
			}
			ULS.SendTraceTag(963016505u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.Medium, "Attempting to recycle the timer service process.");
			try
			{
				try
				{
					SPAdministrationOperation administrationOperation = SPAdministrationOperationClient.AdministrationOperation;
					administrationOperation.DoTimerServiceRestart();
				}
				catch (RemotingException)
				{
					throw new InvalidOperationException(SPResource.GetString("AdminServiceNotStarted"));
				}
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(963016545u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.Medium, "The following error occured while attempting to recycle the timer service: {0}", ex3.ToString());
				throw ex3;
			}
		}
		finally
		{
			Mode = RecycleMode.None;
			SPJobStateManager.AllowResumeAllJobs();
		}
	}
}
