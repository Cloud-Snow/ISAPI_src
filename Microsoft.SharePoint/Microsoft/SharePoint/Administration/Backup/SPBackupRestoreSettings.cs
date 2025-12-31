using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Stores a pattern of settings for a backup or restore operation. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPBackupRestoreSettings : SPAutoSerializingObject
{
	[Persisted]
	private bool m_IsVerbose;

	[Persisted]
	private SPBackupMethodType m_BackupMethod;

	[Persisted]
	private string m_IndividualItem;

	[Persisted]
	private string m_BackupDevice;

	[Persisted]
	private Version m_BuildVersion;

	[Persisted]
	private string m_CurrentCulture;

	[Persisted]
	private string m_CurrentUICulture;

	[Persisted]
	private int m_iUpdateProgress;

	private SPPercentage m_UpdateProgress;

	[Persisted]
	private ushort m_CurrentDirectoryNumber;

	[Persisted]
	private bool m_ConfigurationOnly;

	/// <summary>Gets a value that indicates whether the operation is a backup or a restore. </summary>
	/// <returns>true if the operation is a backup; otherwise, false (in which case it is a restore). </returns>
	public bool IsBackup => this is SPBackupSettings;

	/// <summary>Gets or sets a value that indicates whether the output of the operation is displayed on the console in addition to being logged. </summary>
	/// <returns>true if the output is displayed on the console; otherwise, false. The default is false.</returns>
	public bool IsVerbose
	{
		get
		{
			return m_IsVerbose;
		}
		set
		{
			m_IsVerbose = value;
		}
	}

	/// <summary>Gets or sets the UNC path where the backup is stored. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the full directory where the output of the backup operation, or the source of the restore operation, is stored; for example, \\server_name\folder_name or C:\folder_name.</returns>
	public string BackupDevice
	{
		get
		{
			return m_BackupDevice;
		}
		set
		{
			m_BackupDevice = value;
		}
	}

	internal ushort CurrentDirectoryNumber
	{
		get
		{
			return m_CurrentDirectoryNumber;
		}
		set
		{
			m_CurrentDirectoryNumber = value;
		}
	}

	/// <summary>Gets or sets the content component that is backed up or restored. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the farm or the content component the farm that is backed up or restored. </returns>
	public string IndividualItem
	{
		get
		{
			return m_IndividualItem;
		}
		set
		{
			if (value == null)
			{
				m_IndividualItem = string.Empty;
			}
			else
			{
				m_IndividualItem = value;
			}
		}
	}

	/// <summary>Gets or sets the backup method that will be used or was used. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupMethodType" /> value that identifies the backup method, either Full or Differential.</returns>
	public SPBackupMethodType BackupMethod
	{
		get
		{
			if (ConfigurationOnly)
			{
				return SPBackupMethodType.Full;
			}
			return m_BackupMethod;
		}
		set
		{
			m_BackupMethod = value;
		}
	}

	public bool ConfigurationOnly
	{
		get
		{
			return m_ConfigurationOnly;
		}
		set
		{
			m_ConfigurationOnly = value;
		}
	}

	internal Version BuildVersion
	{
		get
		{
			return m_BuildVersion;
		}
		set
		{
			m_BuildVersion = value;
		}
	}

	internal CultureInfo CurrentCulture
	{
		get
		{
			return new CultureInfo(m_CurrentCulture, useUserOverride: false);
		}
		set
		{
			if (value != null)
			{
				m_CurrentCulture = value.ToString();
			}
		}
	}

	internal CultureInfo CurrentUICulture
	{
		get
		{
			return new CultureInfo(m_CurrentUICulture, useUserOverride: false);
		}
		set
		{
			if (value != null)
			{
				m_CurrentUICulture = value.ToString();
			}
		}
	}

	/// <summary>Gets or sets a value that specifies at what points the operation should report its progress. </summary>
	/// <returns>A <see cref="T:System.Int32" />, from 1 to 100, that represents, as a percentage interval of the whole operation, when the operation should report its progress.</returns>
	/// <exception cref="T:Microsoft.SharePoint.SPException">Caller has tried to set the property to 0.</exception>
	/// <exception cref="T:System.ArgumentException">Caller has tried to set the property to a negative number.- or -Caller has tried to set the property to a value greater than 100.</exception>
	public int UpdateProgress
	{
		get
		{
			return m_UpdateProgress.Value;
		}
		set
		{
			if (value == 0)
			{
				throw new SPException(SPResource.GetString("InvalidPercentage"));
			}
			m_iUpdateProgress = value;
			m_UpdateProgress.Value = value;
		}
	}

	internal SPBackupRestoreSettings()
	{
		m_BackupMethod = SPBackupMethodType.None;
		m_IndividualItem = string.Empty;
		m_iUpdateProgress = 5;
		m_UpdateProgress = new SPPercentage(m_iUpdateProgress);
		m_CurrentCulture = CultureInfo.CurrentCulture.ToString();
		m_CurrentUICulture = CultureInfo.CurrentUICulture.ToString();
	}

	internal bool SetBackupMethod(string backupMethod)
	{
		bool result = true;
		try
		{
			m_BackupMethod = GetBackupMethod(backupMethod);
		}
		catch (ArgumentException)
		{
			m_BackupMethod = SPBackupMethodType.None;
			result = false;
		}
		return result;
	}

	/// <summary>Ensures that the correct type of <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreSettings" />-derived object is being used to hold the settings for the operation. </summary>
	/// <exception cref="T:Microsoft.SharePoint.SPException">The operation is not a backup, but this<see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreSettings" /> object is not of type <see cref="T:Microsoft.SharePoint.Administration.Backup.SPRestoreSettings" />.</exception>
	public virtual void Validate()
	{
		if (!IsBackup && !(this is SPRestoreSettings))
		{
			throw new SPException("This should be a SPRestoreSettings");
		}
	}

	internal virtual void LogSettings(SPBackupRestore br)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.AppendFormat(string.Format(CultureInfo.InvariantCulture, "{0}:{1}", new object[2]
		{
			SPResource.GetString("BackupRestoreSettings"),
			Environment.NewLine
		}));
		stringBuilder.AppendFormat(string.Format(CultureInfo.InvariantCulture, "\t{0}{1}", new object[2]
		{
			IsBackup ? SPResource.GetString("Backup") : SPResource.GetString("Restore"),
			Environment.NewLine
		}));
		stringBuilder.AppendFormat(string.Format(CultureInfo.InvariantCulture, "\t{0}: {1}{2}", new object[3]
		{
			SPResource.GetString("BackupStatusBackupMethod"),
			m_BackupMethod,
			Environment.NewLine
		}));
		stringBuilder.AppendFormat(string.Format(CultureInfo.InvariantCulture, "\t{0}: {1}{2}", new object[3]
		{
			SPResource.GetString("BackupStatusTopComponent"),
			m_IndividualItem,
			Environment.NewLine
		}));
		stringBuilder.AppendFormat(string.Format(CultureInfo.InvariantCulture, "\t{0}: {1}{2}", new object[3]
		{
			SPResource.GetString("BackupStatusDirectory"),
			m_BackupDevice,
			Environment.NewLine
		}));
		stringBuilder.AppendFormat(string.Format(CultureInfo.InvariantCulture, "\t{0}: {1}{2}", new object[3]
		{
			SPResource.GetString("BackupConfigurationOnly"),
			m_ConfigurationOnly,
			Environment.NewLine
		}));
		stringBuilder.AppendFormat(string.Format(CultureInfo.InvariantCulture, "\t{0}: {1}", new object[2]
		{
			SPResource.GetString("BackupUpdateProgress"),
			m_UpdateProgress
		}));
		br.Log(SPBackupRestoreLogSeverity.None, stringBuilder.ToString());
	}

	internal static SPBackupMethodType GetBackupMethod(string backupMethod)
	{
		return (SPBackupMethodType)Enum.Parse(typeof(SPBackupMethodType), backupMethod, ignoreCase: true);
	}

	internal static SPRestoreMethodType GetRestoreMethod(string restoreMethod)
	{
		return (SPRestoreMethodType)Enum.Parse(typeof(SPRestoreMethodType), restoreMethod, ignoreCase: true);
	}

	/// <summary>Creates an <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupSettings" /> object for the specified target and method and other values set to defaults.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupSettings" /> object with all values set to their defaults.</returns>
	/// <param name="directory">The directory where the backup copy is saved.</param>
	/// <param name="backupMethod">The type of backup, either "Full" or "Differential". </param>
	public static SPBackupSettings GetBackupSettings(string directory, string backupMethod)
	{
		SPBackupSettings sPBackupSettings = new SPBackupSettings(SPFarm.Local);
		if (!sPBackupSettings.SetBackupMethod(backupMethod))
		{
			throw new ArgumentException(SPResource.GetString("InvalidBackupMethod"));
		}
		sPBackupSettings.BackupDevice = directory;
		return sPBackupSettings;
	}

	/// <summary>Creates an <see cref="T:Microsoft.SharePoint.Administration.Backup.SPRestoreSettings" /> object with specified source and method and other values set to their defaults. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.Backup.SPRestoreSettings" /> object with all values set to their defaults.</returns>
	/// <param name="directory">The directory where the source of the restore operation; that is the backup copy of the objects being restored, is saved.</param>
	/// <param name="restoreMethod">The type of restore, either "New" or "Overwrite". </param>
	public static SPRestoreSettings GetRestoreSettings(string directory, string restoreMethod)
	{
		SPRestoreSettings sPRestoreSettings = new SPRestoreSettings();
		if (!sPRestoreSettings.SetRestoreMethod(restoreMethod))
		{
			throw new ArgumentException(SPResource.GetString("InvalidRestoreMethod"));
		}
		sPRestoreSettings.BackupDevice = directory;
		return sPRestoreSettings;
	}
}
