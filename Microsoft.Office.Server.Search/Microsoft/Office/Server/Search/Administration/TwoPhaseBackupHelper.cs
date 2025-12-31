using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration.Backup;

namespace Microsoft.Office.Server.Search.Administration;

internal class TwoPhaseBackupHelper
{
	public static void StartFirstPhaseBackupChildren(SPBackupInformation args)
	{
		foreach (SPBackupRestoreObject child in args.Children)
		{
			if (child.IBackupRestore is Microsoft.Office.Server.Search.Administration.ITwoPhaseBackup twoPhaseBackup)
			{
				SPBackupInformation args2 = child.Information as SPBackupInformation;
				twoPhaseBackup.StartFirstPhaseBackup(args2);
			}
		}
	}

	public static void WaitFirstPhaseBackupCompleteChildren(SPBackupInformation args)
	{
		foreach (SPBackupRestoreObject child in args.Children)
		{
			if (child.IBackupRestore is Microsoft.Office.Server.Search.Administration.ITwoPhaseBackup twoPhaseBackup)
			{
				SPBackupInformation args2 = child.Information as SPBackupInformation;
				twoPhaseBackup.WaitFirstPhaseBackupComplete(args2);
			}
		}
	}

	public static void StartSecondPhaseBackupChildren(SPBackupInformation args)
	{
		foreach (SPBackupRestoreObject child in args.Children)
		{
			if (child.IBackupRestore is Microsoft.Office.Server.Search.Administration.ITwoPhaseBackup twoPhaseBackup)
			{
				SPBackupInformation args2 = child.Information as SPBackupInformation;
				twoPhaseBackup.StartSecondPhaseBackup(args2);
			}
		}
	}

	public static void WaitSecondPhaseBackupCompleteChildren(SPBackupInformation args)
	{
		foreach (SPBackupRestoreObject child in args.Children)
		{
			if (child.IBackupRestore is Microsoft.Office.Server.Search.Administration.ITwoPhaseBackup twoPhaseBackup)
			{
				SPBackupInformation args2 = child.Information as SPBackupInformation;
				twoPhaseBackup.WaitSecondPhaseBackupComplete(args2);
			}
		}
	}

	public static void AbortBackupChildren(SPBackupInformation args)
	{
		foreach (SPBackupRestoreObject child in args.Children)
		{
			if (child.IBackupRestore is Microsoft.Office.Server.Search.Administration.ITwoPhaseBackup twoPhaseBackup)
			{
				SPBackupInformation args2 = child.Information as SPBackupInformation;
				try
				{
					twoPhaseBackup.AbortBackup(args2);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1718051637u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Error while aborting backup {0}", ex.ToString());
				}
			}
		}
	}
}
