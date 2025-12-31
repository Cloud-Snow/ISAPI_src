using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Threading;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Represents some farm wide settings used in backup and restore operations.</summary>
[Guid("2A3FB569-7520-4651-8FC4-E9F4F5887688")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPBackupRestoreConfigurationSettings : SPPersistedObject
{
	private delegate object GetObjectDelegated();

	[Persisted]
	private string m_PreviousBackupLocation;

	[Persisted]
	private string m_CurrentBackupLocation;

	[Persisted]
	private bool m_IsBackup = true;

	[Persisted]
	private string m_CurrentBackupXml;

	[Persisted]
	private bool m_CurrentlyRunning;

	[Persisted]
	private int m_BackupThreads = 3;

	[Persisted]
	private int m_RestoreThreads = 3;

	[Persisted]
	private Guid m_PreviousSiteCollectionBackupJobId;

	[Persisted]
	private Guid m_PreviousFarmBackupJobId;

	[Persisted]
	private Guid m_PreviousExportJobId;

	private bool m_Instantiated;

	public bool IsCurrentlyRunning
	{
		get
		{
			return m_CurrentlyRunning;
		}
		internal set
		{
			m_CurrentlyRunning = value;
		}
	}

	/// <summary>Gets or sets the UNC path of the current backup location. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the path to the current backup folder.</returns>
	public string CurrentBackupLocation
	{
		get
		{
			return m_CurrentBackupLocation;
		}
		internal set
		{
			m_CurrentBackupLocation = value;
		}
	}

	/// <summary>Gets or sets a value that indicates whether the current backup or restore operation is a backup operation or a restore operation. </summary>
	/// <returns>true if the current operation is a backup; otherwise, false, in which case the operation is a restore.</returns>
	public bool CurrentIsBackup
	{
		get
		{
			return m_IsBackup;
		}
		internal set
		{
			m_IsBackup = value;
		}
	}

	public int BackupThreads
	{
		get
		{
			return m_BackupThreads;
		}
		set
		{
			if (value < 1 || value > 10)
			{
				throw new ArgumentOutOfRangeException();
			}
			m_BackupThreads = value;
		}
	}

	public int RestoreThreads
	{
		get
		{
			return m_RestoreThreads;
		}
		set
		{
			if (value < 1 || value > 10)
			{
				throw new ArgumentOutOfRangeException();
			}
			m_RestoreThreads = value;
		}
	}

	/// <summary>Gets or sets the full path to the current spbrtoc.xml which holds a history of backup and restore operations. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the path to the current spbrtoc.xml file for the farm. </returns>
	public string CurrentBackupXml
	{
		get
		{
			return m_CurrentBackupXml;
		}
		internal set
		{
			m_CurrentBackupXml = value;
		}
	}

	/// <summary>Gets or sets the UNC path of the last backup location before the current backup location. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the path to the last backup folder.</returns>
	public string PreviousBackupLocation
	{
		get
		{
			return m_PreviousBackupLocation;
		}
		internal set
		{
			if (!string.IsNullOrEmpty(value))
			{
				m_PreviousBackupLocation = value;
			}
		}
	}

	internal Guid PreviousSiteCollectionBackupJobId
	{
		get
		{
			return m_PreviousSiteCollectionBackupJobId;
		}
		set
		{
			m_PreviousSiteCollectionBackupJobId = value;
		}
	}

	internal Guid PreviousFarmBackupJobId
	{
		get
		{
			return m_PreviousFarmBackupJobId;
		}
		set
		{
			m_PreviousFarmBackupJobId = value;
		}
	}

	internal Guid PreviousExportJobId
	{
		get
		{
			return m_PreviousExportJobId;
		}
		set
		{
			m_PreviousExportJobId = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConfigurationSettings" /> class. </summary>
	public SPBackupRestoreConfigurationSettings()
	{
	}

	private SPBackupRestoreConfigurationSettings(SPFarm farm)
		: base(string.Empty, farm)
	{
		m_PreviousBackupLocation = string.Empty;
		m_Instantiated = true;
	}

	/// <summary>Creates an <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConfigurationSettings" /> object for the farm. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConfigurationSettings" /> that represents the backup and restore configuration settings for the farm. </returns>
	/// <param name="farm">The farm for which the backup and restore settings will be presisted.</param>
	public static SPBackupRestoreConfigurationSettings CreateSettings(SPFarm farm)
	{
		if (farm == null)
		{
			return null;
		}
		SPBackupRestoreConsole.ValidateUser();
		SPPersistedObject sPPersistedObject = (SPPersistedObject)RunGetObjectRetries(() => farm.GetObject(string.Empty, farm.Id, typeof(SPBackupRestoreConfigurationSettings)));
		if (sPPersistedObject == null)
		{
			SPConfigurationDatabase.Local.InvalidateNameCache(new SPBackupRestoreConfigurationSettings(farm));
			sPPersistedObject = (SPPersistedObject)RunGetObjectRetries(() => farm.GetObject(string.Empty, farm.Id, typeof(SPBackupRestoreConfigurationSettings)));
		}
		if (sPPersistedObject == null)
		{
			sPPersistedObject = new SPBackupRestoreConfigurationSettings(farm);
		}
		return (SPBackupRestoreConfigurationSettings)sPPersistedObject;
	}

	private static object RunGetObjectRetries(GetObjectDelegated getObjectDelegate)
	{
		object result = null;
		int num = 10;
		int num2 = 1;
		bool flag = true;
		do
		{
			try
			{
				result = getObjectDelegate();
			}
			catch (Exception ex)
			{
				if (flag)
				{
					int delay = SPProvisioningAssistant.GetDelay(num2);
					ULS.SendTraceTag(1731488098u, ULSCat.msoulscat_WSS_Backup_Restore, ULSTraceLevel.Medium, "The object could not be retrieved. Trying again in {0} milliseconds in case this is just a temporary failure " + ex.StackTrace, delay);
					Thread.Sleep(delay);
					num2++;
					flag = num2 <= num;
					continue;
				}
				throw;
			}
			break;
		}
		while (flag);
		return result;
	}

	/// <summary>Sets <see cref="P:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConfigurationSettings.PreviousBackupLocation" /> to an empty string. </summary>
	public void ClearPreviousBackupLocation()
	{
		m_PreviousBackupLocation = string.Empty;
	}

	protected override void OnDeserialization()
	{
		m_Instantiated = true;
		base.OnDeserialization();
	}

	/// <summary>Causes the <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConfigurationSettings" /> object to save its state and propagate changes to all the computers in the server farm while ensuring that there is only one copy in the database. </summary>
	/// <exception cref="T:Microsoft.SharePoint.SPException">There is already a copy of the farm's <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConfigurationSettings" /> in the database.</exception>
	public override void Update()
	{
		if (!m_Instantiated)
		{
			throw new SPException(SPResource.GetString("SPBackupRestoreConfigurationSettingsNotInstantiated"));
		}
		base.Update();
	}
}
