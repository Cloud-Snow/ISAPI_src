using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("BAC62979-E2CF-41E5-80DD-FE634E2F9FF8")]
internal class SearchBaseBackupRestoreTimerJob : SPJobDefinition
{
	private const string DateTimeFormat = "yyyy.MM.dd HH:mm:ss";

	[Persisted]
	private string m_Error;

	[Persisted]
	private Microsoft.Office.Server.Search.Administration.BackupRestoreOperation m_Operation;

	[Persisted]
	private string m_appName;

	[Persisted]
	private int m_Progress;

	[Persisted]
	private bool m_isStartedLongOperation;

	[Persisted]
	private bool m_IsAborted;

	public bool IsAborted
	{
		get
		{
			Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob searchBaseBackupRestoreTimerJob = base.Farm.GetObject(base.Id) as Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob;
			if (searchBaseBackupRestoreTimerJob != null)
			{
				return searchBaseBackupRestoreTimerJob.m_IsAborted;
			}
			return false;
		}
		set
		{
			Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob searchBaseBackupRestoreTimerJob = base.Farm.GetObject(base.Id) as Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob;
			if (!(searchBaseBackupRestoreTimerJob != null))
			{
				return;
			}
			int num = 0;
			while (num < 10)
			{
				searchBaseBackupRestoreTimerJob.m_IsAborted = value;
				try
				{
					searchBaseBackupRestoreTimerJob.Update();
				}
				catch (SPUpdatedConcurrencyException)
				{
					num++;
					continue;
				}
				break;
			}
			if (num >= 10)
			{
				ULS.SendTraceTag(1718051638u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Failed to set SearchBaseBackupRestoreTimerJob.IsAborted for application {0}. Not aborting timer job.", m_appName);
			}
		}
	}

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchBaseBackupRestoreTimerJob_ServerJob_Description, CultureInfo.CurrentCulture);

	internal Microsoft.Office.Server.Search.Administration.BackupRestoreOperation Operation => m_Operation;

	internal string FailureMessage
	{
		get
		{
			return m_Error;
		}
		set
		{
			m_Error = value;
		}
	}

	public string AppName => m_appName;

	internal int Progress
	{
		get
		{
			return m_Progress;
		}
		set
		{
			m_Progress = value;
		}
	}

	internal bool IsStartedLongOperation
	{
		get
		{
			return m_isStartedLongOperation;
		}
		private set
		{
			if (m_isStartedLongOperation != value)
			{
				m_isStartedLongOperation = value;
			}
		}
	}

	public SearchBaseBackupRestoreTimerJob()
	{
	}

	protected SearchBaseBackupRestoreTimerJob(SPServer server, string appName, string jobName, string jobTitle, Microsoft.Office.Server.Search.Administration.BackupRestoreOperation operation)
		: base(GetName(jobName, operation, appName, server.Id.ToString()), server.Farm.TimerService, server, SPJobLockType.Job)
	{
		if (!Enum.IsDefined(typeof(Microsoft.Office.Server.Search.Administration.BackupRestoreOperation), operation))
		{
			throw new InvalidEnumArgumentException("operation", (int)operation, typeof(Microsoft.Office.Server.Search.Administration.BackupRestoreOperation));
		}
		base.Title = string.Format(CultureInfo.CurrentCulture, jobTitle, new object[3]
		{
			GetOperationTitle(operation, invariantCulture: false),
			appName,
			server.Name
		});
		m_Operation = operation;
		m_appName = appName;
	}

	internal void CopyIndexFiles(string src, string dst, bool bValidateDestination)
	{
		SPFarm local = SPFarm.Local;
		if (null != local)
		{
			DirectoryInfo directoryInfo = new DirectoryInfo(src);
			if (!directoryInfo.Exists)
			{
				ULS.SendTraceTag(1684697911u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Source directory '" + directoryInfo.FullName + "' not found");
				return;
			}
			long num = 0L;
			if (bValidateDestination)
			{
				DirectoryInfo directoryInfo2 = new DirectoryInfo(dst);
				if (directoryInfo2.Exists)
				{
					Microsoft.Office.Server.Search.Administration.DirTreeNode dirTreeNode = new Microsoft.Office.Server.Search.Administration.DirTreeNode();
					num = dirTreeNode.Populate(directoryInfo2, 100L);
				}
			}
			Microsoft.Office.Server.Search.Administration.DirTreeNode dirTreeNode2 = new Microsoft.Office.Server.Search.Administration.DirTreeNode();
			long num2 = dirTreeNode2.Populate(directoryInfo, 100L);
			if (bValidateDestination)
			{
				long num3 = int.Parse("60000000", CultureInfo.InvariantCulture);
				if (num2 > num)
				{
					num3 += num2 - num;
				}
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ValidateApplicationPath(dst, num3);
			}
			Microsoft.Office.Server.Search.Administration.BackupRestoreProgress progress = new Microsoft.Office.Server.Search.Administration.BackupRestoreProgress(this, num2);
			IsStartedLongOperation = true;
			Update();
			dirTreeNode2.CopyTo(dst, bCleanupDestination: true, progress);
		}
		else
		{
			ULS.SendTraceTag(1684697912u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SPFarm.Local is null. Skipping CopyIndexFiles.");
		}
	}

	internal static void CreateJobAndWaitForCompletion(Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob job)
	{
		CreateJobAndWaitForCompletion(job, null, 0, TimeSpan.FromDays(30.0));
	}

	internal static void CreateJobAndWaitForCompletion(Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob job, SPBackupRestoreInformation args)
	{
		CreateJobAndWaitForCompletion(job, args, 100, TimeSpan.FromDays(30.0));
	}

	internal static void CreateJobAndWaitForCompletion(Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob job, SPBackupRestoreInformation args, int finalProgress, TimeSpan timeoutTillTimerJobCompletes)
	{
		CreateBackupTimerJob(job);
		WaitTillTimerJobCompletes(job, args, finalProgress, timeoutTillTimerJobCompletes);
	}

	internal static void CreateBackupTimerJob(Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob newJob)
	{
		if (newJob == null)
		{
			throw new ArgumentNullException("newJob");
		}
		Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob searchBaseBackupRestoreTimerJob = (Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob)newJob.Farm.GetObject(newJob.Name, newJob.Parent.Id, newJob.GetType());
		if (searchBaseBackupRestoreTimerJob != null)
		{
			ULS.SendTraceTag(1684697913u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Delete existing Search timer job '{0}'.", newJob.Name);
			searchBaseBackupRestoreTimerJob.Delete();
		}
		newJob.Schedule = new SPOneTimeSchedule(DateTime.Now);
		newJob.Update();
		ULS.SendTraceTag(1684698160u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search timer job '{0}' (id = '{1}') registered.", newJob.Name, newJob.Id.ToString());
	}

	internal static void WaitTillTimerJobCompletes(Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob job, SPBackupRestoreInformation args, int finalProgress)
	{
		WaitTillTimerJobCompletes(job, args, finalProgress, TimeSpan.FromMinutes(15.0));
	}

	internal static void WaitTillTimerJobCompletes(Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob job, SPBackupRestoreInformation args, int finalProgress, TimeSpan timeoutTillTimerJobCompletes)
	{
		ULS.SendTraceTag(1684698161u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Waiting for Search timer job '{0}' to complete.", job.Id.ToString());
		int num = 0;
		if (args != null)
		{
			num = args.CurrentProgress;
		}
		DateTime dateTime = DateTime.Now + timeoutTillTimerJobCompletes;
		while (dateTime > DateTime.Now)
		{
			Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob searchBaseBackupRestoreTimerJob = job.Farm.GetObject(job.Id) as Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob;
			if (searchBaseBackupRestoreTimerJob != null && args != null)
			{
				int num2 = num + (int)((double)(finalProgress - num) * (double)searchBaseBackupRestoreTimerJob.Progress / 100.0);
				if (args.CurrentProgress != num2)
				{
					args.CurrentProgress = num2;
				}
			}
			IEnumerable<SPJobHistory> historyEntries = job.HistoryEntries;
			if (historyEntries.Count() > 0 || searchBaseBackupRestoreTimerJob == null)
			{
				bool flag = false;
				bool flag2 = false;
				string text = string.Empty;
				foreach (SPJobHistory item in historyEntries)
				{
					if (item.Status == SPRunningJobStatus.Failed)
					{
						ULS.SendTraceTag(1684698162u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search timer job '{0}' (id = '{1}') failed on server '{2}': {3}", job.Name, job.Id.ToString(), job.Server.Name, item.ErrorMessage);
						text = item.ErrorMessage;
						flag = true;
					}
					else if (item.Status == SPRunningJobStatus.Succeeded)
					{
						flag2 = true;
					}
					else if (string.IsNullOrEmpty(text))
					{
						text = item.Status.ToString();
					}
				}
				if (flag || (!flag2 && searchBaseBackupRestoreTimerJob == null))
				{
					throw new InvalidOperationException(text);
				}
				if (flag2)
				{
					return;
				}
			}
			Thread.Sleep(5000);
		}
		ULS.SendTraceTag(1684698164u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Failed to {0} because timeout reached (Search timer job '{1}'). Check the logs on server '{2}'.", GetOperationTitle(job.Operation, invariantCulture: true), job.Id.ToString(), job.Server.Name);
		job.Delete();
		throw new TimeoutException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.OperationTimeout, CultureInfo.CurrentUICulture), new object[1] { timeoutTillTimerJobCompletes.TotalSeconds }));
	}

	internal static string GetName(string jobName, Microsoft.Office.Server.Search.Administration.BackupRestoreOperation operation, string applicationName, string serverName)
	{
		return string.Format(CultureInfo.InvariantCulture, jobName, new object[3]
		{
			GetOperationTitle(operation, invariantCulture: true),
			applicationName,
			serverName
		});
	}

	private static string GetOperationTitle(Microsoft.Office.Server.Search.Administration.BackupRestoreOperation operation, bool invariantCulture)
	{
		switch (operation)
		{
		case Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.Pause:
			if (!invariantCulture)
			{
				return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_Pause);
			}
			return Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_Pause);
		case Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.Resume:
			if (!invariantCulture)
			{
				return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_Resume);
			}
			return Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_Resume);
		case Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.Backup:
			if (!invariantCulture)
			{
				return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_Backup);
			}
			return Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_Backup);
		case Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.Restore:
			if (!invariantCulture)
			{
				return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_Restore);
			}
			return Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_Restore);
		case Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.Unprovision:
			if (!invariantCulture)
			{
				return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_Unprovision);
			}
			return Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_Unprovision);
		case Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.Provision:
			if (!invariantCulture)
			{
				return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_Provision);
			}
			return Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_Provision);
		case Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.Dismount:
			if (!invariantCulture)
			{
				return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_Dismount);
			}
			return Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_Dismount);
		case Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.Mount:
			if (!invariantCulture)
			{
				return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_Mount);
			}
			return Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_Mount);
		case Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.FirstPhase:
			if (!invariantCulture)
			{
				return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_FirstPhase);
			}
			return Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_FirstPhase);
		case Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.SecondPhase:
			if (!invariantCulture)
			{
				return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_SecondPhase);
			}
			return Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_SecondPhase);
		case Microsoft.Office.Server.Search.Administration.BackupRestoreOperation.UnprovisionComponents:
			if (!invariantCulture)
			{
				return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_UnprovisionComponents);
			}
			return Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.BackupRestoreOperation_UnprovisionComponents);
		default:
			throw new ArgumentOutOfRangeException("operation", operation, string.Empty);
		}
	}
}
