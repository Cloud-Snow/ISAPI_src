using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.ServiceModel;
using System.Threading;
using Microsoft.Ceres.Common.Utils;
using Microsoft.Ceres.CoreServices.Admin;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.CoreServices.Tools.Management.SystemController;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.SearchCore.Admin;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("DF3923FF-9FC4-4CFF-8802-71404B89678A")]
internal class BRIndexComponent : SPPersistedObject, IBackupRestore, Microsoft.Office.Server.Search.Administration.ITwoPhaseBackup
{
	internal const string ComponentName = "IndexController";

	protected const int WaitFirstPhaseSleepTime = 10000;

	protected const int WaitSecondPhaseSleepTime = 5000;

	protected const int WaitRestoreSleepTime = 10000;

	protected const int WaitPauseSleepTime = 10000;

	protected const int NumRetriesWhileNoEndPoint = 10;

	private const int ProgressTimeoutHours = 5;

	protected const int AdminConnectionSleepTime = 15000;

	protected const int AdminMaxConnectionSleepTime = 180000;

	protected const int SmallestReportedProgressInterval = 2;

	protected readonly TimeSpan AdminComponentRetryTimeout = TimeSpan.FromHours(1.0);

	private IDictionary<string, string> backupHandles;

	private SPBackupRestoreInformation restoreArgs;

	protected SearchServiceApplication Application { get; set; }

	string IBackupRestore.Name
	{
		get
		{
			return "IndexController";
		}
		set
		{
		}
	}

	ulong IBackupRestore.DiskSizeRequired
	{
		get
		{
			ulong num = ((Application == null) ? 0 : FindDiskSpaceRequired());
			Log(null, SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_FindDiskSpace), new object[1] { num }));
			return num;
		}
	}

	bool IBackupRestore.CanSelectForBackup
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	bool IBackupRestore.CanSelectForRestore
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	bool IBackupRestore.CanRenameOnRestore => true;

	public BRIndexComponent()
	{
		backupHandles = null;
	}

	public BRIndexComponent(string name, SearchServiceApplication parent)
		: base(name, parent)
	{
		Application = parent;
		backupHandles = null;
	}

	bool IBackupRestore.OnAbort(object sender, SPBackupRestoreInformation args)
	{
		return true;
	}

	void IBackupRestore.AddBackupObjects(SPBackupRestoreObject parent)
	{
		AddBackupObjects(parent, null);
	}

	internal void AddBackupObjects(SPBackupRestoreObject parent, SearchServiceApplication ssa)
	{
		Log(null, SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_AddMessage), new object[1] { base.Name }));
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPTypeName", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_Name_Text));
		sPBackupRestoreObject.Information.SetParameter("SPDescription", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_Description_Text));
		Application = ssa;
	}

	bool IBackupRestore.OnPrepareBackup(object sender, SPBackupInformation args)
	{
		return true;
	}

	bool IBackupRestore.OnBackup(object sender, SPBackupInformation args)
	{
		return true;
	}

	bool IBackupRestore.OnBackupComplete(object sender, SPBackupInformation args)
	{
		backupHandles = null;
		return true;
	}

	bool IBackupRestore.OnPreRestore(object sender, SPRestoreInformation args)
	{
		restoreArgs = args;
		return true;
	}

	bool IBackupRestore.OnRestore(object sender, SPRestoreInformation args)
	{
		return true;
	}

	bool IBackupRestore.OnPostRestore(object sender, SPRestoreInformation args)
	{
		return true;
	}

	private string StartFirstPhaseBackupInternal(SPBackupInformation args, string indexSystemName)
	{
		Log(args, SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_FirstPhaseBackup), new object[1] { indexSystemName }));
		string result = RetryWhileNoEndPoint((IIndexControllerManagementAgent ag) => ag.StartFirstPhase(indexSystemName, args.Location), args, Guid.Empty);
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437959u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_IndexBackupFirstPhaseStarted, indexSystemName);
		return result;
	}

	public void StartFirstPhaseBackup(SPBackupInformation args)
	{
		if (backupHandles != null)
		{
			Log(args, SPBackupRestoreLogSeverity.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_BackupAlreadyRunning));
			return;
		}
		backupHandles = new Dictionary<string, string>();
		foreach (string indexSystem in GetIndexSystems(args, Guid.Empty))
		{
			backupHandles.Add(indexSystem, StartFirstPhaseBackupInternal(args, indexSystem));
		}
	}

	private void WaitFirstPhaseBackupCompleteInternal(SPBackupInformation args, string indexSystemName, string handle)
	{
		Log(args, SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_WaitFirstPhase), new object[1] { indexSystemName }));
		WaitPhaseComplete(args, indexSystemName, (IIndexControllerManagementAgent ag) => ag.ProgressFirstPhase(handle), 10000);
		Log(args, SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_DoneFirstPhase), new object[1] { indexSystemName }));
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437960u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_IndexBackupFirstPhaseCompleted, indexSystemName);
	}

	public void WaitFirstPhaseBackupComplete(SPBackupInformation args)
	{
		foreach (KeyValuePair<string, string> backupHandle in backupHandles)
		{
			WaitFirstPhaseBackupCompleteInternal(args, backupHandle.Key, backupHandle.Value);
		}
	}

	private void StartSecondPhaseBackupInternal(SPBackupInformation args, string indexSystemName, string handle)
	{
		if (RetryWhileNoEndPoint((IIndexControllerManagementAgent ag) => ag.ProgressFirstPhase(handle), args, Guid.Empty) < 100)
		{
			Log(args, SPBackupRestoreLogSeverity.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_NotFirstPhaseWait));
			while (RetryWhileNoEndPoint((IIndexControllerManagementAgent ag) => ag.ProgressFirstPhase(handle), args, Guid.Empty) < 100)
			{
				Thread.Sleep(10000);
			}
			Log(args, SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_DoneFirstPhase)));
		}
		Log(args, SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_SecondPhaseBackup), new object[1] { indexSystemName }));
		RetryWhileNoEndPoint(delegate(IIndexControllerManagementAgent ag)
		{
			ag.StartSecondPhase(handle);
		}, args, Guid.Empty);
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437961u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_IndexBackupSecondPhaseStarted, indexSystemName);
	}

	public void StartSecondPhaseBackup(SPBackupInformation args)
	{
		foreach (KeyValuePair<string, string> backupHandle in backupHandles)
		{
			StartSecondPhaseBackupInternal(args, backupHandle.Key, backupHandle.Value);
		}
	}

	private void WaitSecondPhaseBackupCompleteInternal(SPBackupInformation args, string indexSystemName, string handle)
	{
		Log(args, SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_WaitSecondPhase), new object[1] { indexSystemName }));
		WaitPhaseComplete(args, indexSystemName, (IIndexControllerManagementAgent ag) => ag.ProgressSecondPhase(handle), 5000);
		Log(args, SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_DoneSecondPhase), new object[1] { indexSystemName }));
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437962u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_IndexBackupSecondPhaseCompleted, indexSystemName);
	}

	public void WaitSecondPhaseBackupComplete(SPBackupInformation args)
	{
		List<KeyValuePair<string, string>> list = backupHandles.ToList();
		foreach (KeyValuePair<string, string> item in list)
		{
			WaitSecondPhaseBackupCompleteInternal(args, item.Key, item.Value);
			backupHandles.Remove(item.Key);
		}
		backupHandles = null;
	}

	private void AbortBackupInternal(SPBackupInformation args, string indexSystemName, string handle)
	{
		Log(args, SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_AbortBackup), new object[1] { indexSystemName }));
		RetryWhileNoEndPoint(delegate(IIndexControllerManagementAgent ag)
		{
			ag.AbortBackup(handle);
		}, args, Guid.Empty);
	}

	public void AbortBackup(SPBackupInformation args)
	{
		if (backupHandles == null)
		{
			Log(args, SPBackupRestoreLogSeverity.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_AbortNonExisting));
			return;
		}
		List<KeyValuePair<string, string>> list = backupHandles.ToList();
		foreach (KeyValuePair<string, string> item in list)
		{
			AbortBackupInternal(args, item.Key, item.Value);
			backupHandles.Remove(item.Key);
		}
		backupHandles = null;
	}

	private void WaitPhaseComplete(SPBackupInformation args, string indexSystemName, Func<IIndexControllerManagementAgent, int> getProgress, int sleepTime)
	{
		DateTime value = DateTime.UtcNow.AddHours(5.0);
		int num = 0;
		int num2 = 0;
		for (int num3 = RetryWhileNoEndPoint(getProgress, args, Guid.Empty); num3 < 100; num3 = RetryWhileNoEndPoint(getProgress, args, Guid.Empty))
		{
			if (num3 - num > 2)
			{
				num = num3;
				args.CurrentProgress = num3;
			}
			if (num3 > num2)
			{
				num2 = num3;
				value = DateTime.UtcNow.AddHours(5.0);
			}
			else if (DateTime.UtcNow.CompareTo(value) > 0)
			{
				Log(args, SPBackupRestoreLogSeverity.Error, "Backup/Restore operation timed out.");
				Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437963u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_IndexBackupFailed, indexSystemName, "Backup timed out.");
				throw new TimeoutException("Backup/Restore operation timed out.");
			}
			Thread.Sleep(sleepTime);
		}
		args.CurrentProgress = 100;
	}

	private ulong FindDiskSpaceRequired()
	{
		ulong num = 0uL;
		foreach (string indexSystem in GetIndexSystems(null, Guid.Empty))
		{
			ulong num2 = num;
			Func<IIndexControllerManagementAgent, long> action = (IIndexControllerManagementAgent ag) => ag.DiskSize(indexSystem);
			num = num2 + (ulong)RetryWhileNoEndPoint(action, null, Guid.Empty);
		}
		return num;
	}

	private void DoActualRestoreInternal(SPBackupRestoreInformation args, Guid ssaId, string indexSystemName)
	{
		Log(args, SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_RestoreStarted)));
		string restoreHandle = RetryWhileNoEndPoint((IIndexControllerManagementAgent ag) => ag.Restore(indexSystemName, args.Location, allReplicas: false, allowMove: false), args, ssaId);
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437964u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_IndexRestoreStarted, indexSystemName);
		int num = 0;
		int num2 = 0;
		DateTime value = DateTime.UtcNow.AddHours(5.0);
		for (int num3 = RetryWhileNoEndPoint((IIndexControllerManagementAgent ag) => ag.ProgressRestore(restoreHandle), args, ssaId); num3 < 100; num3 = RetryWhileNoEndPoint((IIndexControllerManagementAgent ag) => ag.ProgressRestore(restoreHandle), args, ssaId))
		{
			if (num3 - 2 > num && restoreArgs != null)
			{
				restoreArgs.CurrentProgress = num3;
				num = num3;
			}
			if (num3 > num2)
			{
				num2 = num3;
				value = DateTime.UtcNow.AddHours(5.0);
			}
			else if (DateTime.UtcNow.CompareTo(value) > 0)
			{
				Log(args, SPBackupRestoreLogSeverity.Error, "Backup/Restore operation timed out.");
				Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437965u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_IndexRestoreFailed, indexSystemName, "Restore timed out.");
				throw new TimeoutException("Backup/Restore operation timed out.");
			}
			Thread.Sleep(10000);
		}
		if (restoreArgs != null)
		{
			restoreArgs.CurrentProgress = 100;
		}
		restoreArgs = null;
		Log(args, SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_RestoreDone), new object[1] { indexSystemName }));
		Microsoft.Ceres.Diagnostics.ULS.SendMappedEventTag(3437966u, Microsoft.Ceres.Diagnostics.ULSEvent.eventSearch_IndexRestoreCompleted, indexSystemName);
	}

	internal void DoActualRestore(SPBackupRestoreInformation args, Guid ssaId)
	{
		foreach (string indexSystem in GetIndexSystems(args, ssaId))
		{
			DoActualRestoreInternal(args, ssaId, indexSystem);
		}
	}

	private IEnumerable<string> GetIndexSystems(SPBackupRestoreInformation args, Guid ssaId)
	{
		return RetryWhileNoEndPoint((IIndexControllerManagementAgent ag) => ag.IndexSystemNames, args, ssaId);
	}

	protected void RetryWhileNoEndPoint(Action<IAdminServiceManagementAgent, IIndexControllerManagementAgent> action, SPBackupRestoreInformation args, Guid ssaId)
	{
		RetryWhileNoEndPoint(action, args, ssaId, AdminComponentRetryTimeout);
	}

	protected void RetryWhileNoEndPoint(Action<IAdminServiceManagementAgent, IIndexControllerManagementAgent> action, SPBackupRestoreInformation args, Guid ssaId, TimeSpan retryTimeout)
	{
		Exception ex = null;
		DateTime utcNow = DateTime.UtcNow;
		int num = 1;
		while (DateTime.UtcNow - utcNow < retryTimeout)
		{
			SystemClient client = null;
			try
			{
				IIndexControllerManagementAgent indexControllerAgent = GetIndexControllerAgent(args, ssaId, out client);
				IAdminServiceManagementAgent adminServiceAgent = GetAdminServiceAgent(client);
				action(adminServiceAgent, indexControllerAgent);
				return;
			}
			catch (ControllerException ex2)
			{
				ex = ex2;
			}
			catch (EndpointNotFoundException ex3)
			{
				ex = ex3;
			}
			catch (ServerTooBusyException ex4)
			{
				ex = ex4;
			}
			catch (InvalidOperationException ex5)
			{
				ex = ex5;
			}
			catch (TimeoutException ex6)
			{
				ex = ex6;
			}
			catch (FaultException exception)
			{
				throw exception.PreserveStackTrace();
			}
			catch (CommunicationException ex7)
			{
				ex = ex7;
			}
			finally
			{
				client?.Disconnect();
			}
			int val = num * 15000;
			val = Math.Min(val, 180000);
			Log(args, SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_ConnectionError), new object[1] { val }));
			Log(args, SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_LogWCFError), new object[2] { ex.Message, ex.StackTrace }));
			Thread.Sleep(val);
			num++;
		}
		throw ex.PreserveStackTrace();
	}

	private T RetryWhileNoEndPoint<T>(Func<IIndexControllerManagementAgent, T> action, SPBackupRestoreInformation args, Guid ssaId)
	{
		T retval = default(T);
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			retval = RetryWhileNoEndPoint(action, args, ssaId, AdminComponentRetryTimeout);
		});
		return retval;
	}

	private T RetryWhileNoEndPoint<T>(Func<IIndexControllerManagementAgent, T> action, SPBackupRestoreInformation args, Guid ssaId, TimeSpan retryTimeout)
	{
		Exception ex = null;
		DateTime utcNow = DateTime.UtcNow;
		int num = 1;
		while (DateTime.UtcNow - utcNow < retryTimeout)
		{
			SystemClient client = null;
			try
			{
				IIndexControllerManagementAgent indexControllerAgent = GetIndexControllerAgent(args, ssaId, out client);
				return action(indexControllerAgent);
			}
			catch (ControllerException ex2)
			{
				ex = ex2;
			}
			catch (EndpointNotFoundException ex3)
			{
				ex = ex3;
			}
			catch (ServerTooBusyException ex4)
			{
				ex = ex4;
			}
			catch (InvalidOperationException ex5)
			{
				ex = ex5;
			}
			catch (TimeoutException ex6)
			{
				ex = ex6;
			}
			catch (FaultException ex7)
			{
				ex = ex7;
				if (!ex7.Message.Contains("IndexController not currently available"))
				{
					throw ex7.PreserveStackTrace();
				}
			}
			catch (CommunicationException ex8)
			{
				ex = ex8;
			}
			finally
			{
				client?.Disconnect();
			}
			int val = num * 15000;
			val = Math.Min(val, 180000);
			Log(args, SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_ConnectionError), new object[1] { val }));
			Log(args, SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_IndexComponent_LogWCFError), new object[1] { ex.Message }));
			Thread.Sleep(val);
			num++;
		}
		throw ex.PreserveStackTrace();
	}

	protected void RetryWhileNoEndPoint(Action<IIndexControllerManagementAgent> action, SPBackupRestoreInformation args, Guid ssaId)
	{
		RetryWhileNoEndPoint(delegate(IIndexControllerManagementAgent ag)
		{
			action(ag);
			return 0;
		}, args, ssaId);
	}

	private IIndexControllerManagementAgent GetIndexControllerAgent(SPBackupRestoreInformation args, Guid ssaId, out SystemClient client)
	{
		if (args != null)
		{
			Application = SearchServiceApplication.GetApplication((ssaId == Guid.Empty) ? args.Parent.Id : ssaId);
		}
		client = Application.GetSystemClient();
		IIndexControllerManagementAgent managementAgentClient = client.GetManagementAgentClient<IIndexControllerManagementAgent>(client.NodeName, "IndexController");
		if (managementAgentClient != null)
		{
			return managementAgentClient;
		}
		throw new ControllerException("Unknown error connecting to the index controller management agent.");
	}

	private static IAdminServiceManagementAgent GetAdminServiceAgent(SystemClient client)
	{
		if (client == null)
		{
			throw new ControllerException("No client available to connect to admin service agent.");
		}
		IAdminServiceManagementAgent managementAgentClient = client.GetManagementAgentClient<IAdminServiceManagementAgent>(client.NodeName, "AdminService");
		if (managementAgentClient != null)
		{
			return managementAgentClient;
		}
		throw new ControllerException("Unknown error connecting to the admin service management agent.");
	}

	private static void Log(SPBackupRestoreInformation args, SPBackupRestoreLogSeverity severity, string message)
	{
		if (args == null)
		{
			Microsoft.Office.Server.Diagnostics.ULS.SendTraceTag(1414216u, Microsoft.Office.Server.Diagnostics.ULSCat.msoulscat_SEARCH_Admin, Microsoft.Office.Server.Diagnostics.ULSTraceLevel.Verbose, message);
		}
		else
		{
			args.Log(severity, message);
		}
	}
}
