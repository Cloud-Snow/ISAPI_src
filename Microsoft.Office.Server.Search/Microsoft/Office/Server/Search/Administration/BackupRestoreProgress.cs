using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

internal class BackupRestoreProgress : Microsoft.Office.Server.Search.Administration.FileCopyProgressIndicator
{
	private Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob m_Job;

	private long m_TotalSize;

	internal override ulong Processed
	{
		set
		{
			int num = ((m_TotalSize != 0) ? ((int)((double)value / (double)m_TotalSize * 100.0)) : 0);
			if (num < 0)
			{
				num = 0;
			}
			if (num > 100)
			{
				num = 100;
			}
			if (num - m_Job.Progress <= 0)
			{
				return;
			}
			if (m_Job.IsAborted)
			{
				throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_OperationAborted));
			}
			m_Job.Progress = num;
			try
			{
				m_Job.Update();
			}
			catch (SPUpdatedConcurrencyException ex)
			{
				if (m_Job.IsAborted)
				{
					throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_OperationAborted));
				}
				ULS.SendTraceTag(1718051636u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Ignoring exception in BackupRestoreProgress.Processed: {0}", ex.ToString());
			}
		}
	}

	internal BackupRestoreProgress(Microsoft.Office.Server.Search.Administration.SearchBaseBackupRestoreTimerJob job, long totalSize)
	{
		if (job == null)
		{
			throw new ArgumentNullException("job");
		}
		m_Job = job;
		m_TotalSize = totalSize;
	}
}
