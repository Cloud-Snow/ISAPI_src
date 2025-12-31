using System;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Search.Administration;

[Guid("3F25C90C-4C46-4939-AADB-61D53E8BFEE6")]
internal sealed class SPSearchLastBackup : SPPersistedObject
{
	[Persisted]
	private DateTime m_lastBackup;

	public SPSearchLastBackup()
	{
	}

	internal SPSearchLastBackup(SPSearchServiceInstance instance)
		: base(string.Empty, instance)
	{
		m_lastBackup = DateTime.Now;
	}

	internal bool IsTimeElapsed(TimeSpan maxBackupTime)
	{
		if (m_lastBackup < DateTime.Now)
		{
			return DateTime.Now.Subtract(m_lastBackup).CompareTo(maxBackupTime) > 0;
		}
		return false;
	}

	internal static SPSearchLastBackup GetSPSearchLastBackupObj(SPSearchServiceInstance instance)
	{
		if (instance == null)
		{
			throw new ArgumentNullException("instance");
		}
		return instance.GetChild<SPSearchLastBackup>();
	}

	internal static SPSearchLastBackup CreateSPSearchLastBackupObj(SPSearchServiceInstance instance)
	{
		SPSearchLastBackup sPSearchLastBackupObj = GetSPSearchLastBackupObj(instance);
		if (sPSearchLastBackupObj != null)
		{
			ULS.SendTraceTag(1684761651u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Delete SPSearchLastBackup object (child  of SPSearchServiceInstance on server '{0}').", instance.Server.Name);
			try
			{
				sPSearchLastBackupObj.Delete();
			}
			catch (SPDeletedConcurrencyException)
			{
			}
		}
		SPSearchLastBackup sPSearchLastBackup = new SPSearchLastBackup(instance);
		sPSearchLastBackup.Update();
		ULS.SendTraceTag(1684761652u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Persisted a new SPSearchLastBackup object (child of SPSearchSerrviceInstance on server '{0}').", instance.Server.Name);
		return sPSearchLastBackup;
	}
}
