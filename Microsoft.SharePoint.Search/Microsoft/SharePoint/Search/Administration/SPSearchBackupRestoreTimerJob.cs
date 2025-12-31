using System;
using System.Data.SqlClient;
using System.IO;
using System.Runtime.InteropServices;
using System.ServiceProcess;
using Microsoft.Search.Administration.Security;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Search.Administration;

[Guid("E9AEFC12-DD4F-46bd-B380-A2296BE2182C")]
internal sealed class SPSearchBackupRestoreTimerJob : SearchBaseBackupRestoreTimerJob
{
	internal const string SPSearchBackupRestoreTimerJobName = "SearchBR ({0}) app {1} server {2}";

	[Persisted]
	private string m_IndexPath;

	[Persisted]
	private string m_BackupPath;

	public SPSearchBackupRestoreTimerJob()
	{
	}

	internal SPSearchBackupRestoreTimerJob(SPServer server, string appName, string indexPath, string backupPath, BackupRestoreOperation operation)
		: base(server, appName, "SearchBR ({0}) app {1} server {2}", StringResourceManager.GetString(LocStringId.SPSearchBackupRestoreTimerJob_ServerJob_Title), operation)
	{
		ULS.SendTraceTag(1684761392u, ULSCat.msoulscat_SEARCH_Backup, ULSTraceLevel.High, "Registering backup/restore timer job '{0}'.", base.Name);
		m_IndexPath = indexPath;
		m_BackupPath = backupPath;
	}

	public override void Execute(Guid targetInstanceId)
	{
		try
		{
			switch (base.Operation)
			{
			case BackupRestoreOperation.Pause:
			{
				SPSearchServiceInstance value2 = SPServer.Local.ServiceInstances.GetValue<SPSearchServiceInstance>();
				value2.PauseSearchApplication(2);
				break;
			}
			case BackupRestoreOperation.Resume:
			{
				SPSearchServiceInstance value = SPServer.Local.ServiceInstances.GetValue<SPSearchServiceInstance>();
				value.ResumeSearchApplication(2);
				break;
			}
			case BackupRestoreOperation.Unprovision:
			{
				SPSearchServiceInstance value4 = SPServer.Local.ServiceInstances.GetValue<SPSearchServiceInstance>();
				value4.GathererApplication.Unprovision();
				new ApplicationsRegistry("Software\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\Search").UnprovisionStaleApplications();
				value4.Status = SPObjectStatus.Offline;
				value4.Update();
				break;
			}
			case BackupRestoreOperation.Provision:
			{
				SPSearchServiceInstance value3 = SPServer.Local.ServiceInstances.GetValue<SPSearchServiceInstance>();
				value3.lastFarmAdminCredentialsVersion = -1L;
				value3.Update();
				SqlConnection.ClearAllPools();
				value3.Provision();
				break;
			}
			case BackupRestoreOperation.Backup:
				CopyIndexFiles(m_IndexPath, m_BackupPath, bValidateDestination: false);
				break;
			case BackupRestoreOperation.Restore:
			{
				ServiceController serviceController = new ServiceController("SPSearch4");
				if (serviceController.Status == ServiceControllerStatus.Running)
				{
					DirectoryInfo directoryInfo = new DirectoryInfo(m_IndexPath);
					SPServer.CreateSecureDirectory(directoryInfo.Parent.FullName);
					CopyIndexFiles(m_BackupPath, m_IndexPath, bValidateDestination: true);
					break;
				}
				throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.Administration_ServiceIsOffline));
			}
			default:
				throw new ArgumentOutOfRangeException("Operation", base.Operation, string.Empty);
			}
		}
		catch (Exception ex)
		{
			base.FailureMessage = ex.ToString();
			Update();
			ULS.SendTraceTag(1684761393u, ULSCat.msoulscat_SEARCH_Backup, ULSTraceLevel.High, "SPSearchBackupRestoreTimerJob - An exception occurred while executing job '{0}' - {1}", base.Id.ToString(), ex.ToString());
			throw;
		}
		ULS.SendTraceTag(1684761394u, ULSCat.msoulscat_SEARCH_Backup, ULSTraceLevel.Verbose, "End SPSearchBackupRestoreTimerJob.Execute");
	}
}
