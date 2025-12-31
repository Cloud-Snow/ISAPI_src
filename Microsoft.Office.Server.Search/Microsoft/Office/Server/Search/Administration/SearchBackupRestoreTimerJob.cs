using System;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Search.Administration.Security;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("D4075ECA-F63E-4b7d-B2C2-7F56EC3460EC")]
internal sealed class SearchBackupRestoreTimerJob : Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob
{
	internal const string SearchBackupRestoreTimerJobName = "SearchBR ({0}) app {1} server {2}";

	[Persisted]
	private string m_IndexPath;

	[Persisted]
	private string m_BackupPath;

	public SearchBackupRestoreTimerJob()
	{
	}

	internal SearchBackupRestoreTimerJob(SPServer server, string appName, string indexPath, string backupPath, Microsoft.Office.Server.Search.Administration.BackupRestoreOperation operation)
		: base(server, appName, "SearchBR ({0}) app {1} server {2}", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchBackupRestoreTimerJob_ServerJob_Title), operation)
	{
		m_IndexPath = indexPath;
		m_BackupPath = backupPath;
	}

	public override void Execute(Guid targetInstanceId)
	{
		try
		{
			switch (base.Operation)
			{
			case Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.Unprovision:
				new Microsoft.Office.Server.Search.Administration.GathererApplication(base.AppName).Unprovision();
				break;
			case Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.UnprovisionComponents:
				new Microsoft.Search.Administration.Security.ApplicationsRegistry("Software\\Microsoft\\Office Server\\16.0\\Search").UnprovisionApplicationsStartingWith(base.AppName);
				break;
			default:
				throw new ArgumentOutOfRangeException("Operation", base.Operation, string.Empty);
			case Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.Backup:
			case Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.Restore:
			case Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.FirstPhase:
			case Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.SecondPhase:
				break;
			}
		}
		catch (Exception ex)
		{
			base.FailureMessage = ex.ToString();
			Update();
			ULS.SendTraceTag(1684697908u, ULSCat.msoulscat_SEARCH_Backup, ULSTraceLevel.High, "SearchBackupRestoreTimerJob - An exception occurred while executing job '{0}'", base.Id.ToString());
			throw;
		}
		ULS.SendTraceTag(1684697909u, ULSCat.msoulscat_SEARCH_Backup, ULSTraceLevel.Verbose, "End SearchBackupRestoreTimerJob.Execute");
	}

	private void CopyFiles(string[] files, string srcDir, string dstDir)
	{
		int num = 0;
		int num2 = 0;
		while (-1 != (num2 = srcDir.IndexOf(Path.DirectorySeparatorChar, num2)))
		{
			num2++;
			if (num2 == srcDir.Length)
			{
				break;
			}
			num++;
		}
		long num3 = 0L;
		foreach (string fileName in files)
		{
			num3 += new FileInfo(fileName).Length;
		}
		Microsoft.Office.Server.Search.Administration.BackupRestoreProgress progress = new Microsoft.Office.Server.Search.Administration.BackupRestoreProgress(this, num3);
		Microsoft.Office.Server.Search.Administration.FileCopier fileCopier = new Microsoft.Office.Server.Search.Administration.FileCopier(progress);
		foreach (string text in files)
		{
			num2 = 0;
			for (int k = 0; k <= num; k++)
			{
				num2 = text.IndexOf(Path.DirectorySeparatorChar, num2) + 1;
			}
			string text2 = Path.Combine(dstDir, text.Substring(num2));
			DirectoryInfo directoryInfo = new DirectoryInfo(Path.GetDirectoryName(text2));
			if (!directoryInfo.Exists)
			{
				directoryInfo.Create();
			}
			ULS.SendTraceTag(1684697910u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Copying file {0} to {1}", text, text2);
			fileCopier.Copy(text, text2);
		}
		fileCopier.Finish();
	}
}
