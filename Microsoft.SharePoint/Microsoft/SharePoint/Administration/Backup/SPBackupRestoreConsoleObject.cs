using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Represents a particular backup or restore operation. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPBackupRestoreConsoleObject
{
	private SPBackupRestore m_BackupRestore;

	private SPBackupRestoreHistory m_History;

	private DateTime m_LastAccessed;

	private string m_ThreadErrorMessage;

	internal DateTime LastAccessed => m_LastAccessed;

	internal SPBackupRestore BackupRestore
	{
		get
		{
			UpdateTime();
			return m_BackupRestore;
		}
	}

	internal SPBackupRestoreHistory History
	{
		get
		{
			UpdateTime();
			return m_History;
		}
	}

	public bool BackupWasConfigurationOnly
	{
		get
		{
			if (m_BackupRestore is SPRestore sPRestore)
			{
				return sPRestore.BackupWasConfigurationOnly;
			}
			return false;
		}
	}

	/// <summary>Gets a value that indicates whether the operation is a backup or a restore. </summary>
	/// <returns>true if the operation is a backup; otherwise, false, in which case the operation is a restore.</returns>
	public bool IsBackup => m_BackupRestore.IsBackup;

	/// <summary>Gets the total number of warnings that have occurred during the backup or restore operation. </summary>
	/// <returns>A <see cref="T:System.UInt32" /> that represents the total number of warnings that have occurred so far. </returns>
	public uint WarningCount => m_BackupRestore.WarningCount;

	/// <summary>Gets the total number of errors that have occurred during the backup or restore operation. </summary>
	/// <returns>A <see cref="T:System.UInt32" /> that represents the total number of errors that have occurred so far. </returns>
	public uint ErrorCount => m_BackupRestore.ErrorCount;

	/// <summary>Gets the unique ID of the backup or restore operation. </summary>
	/// <returns>A <see cref="T:System.Guid" /> that identifies the operation.</returns>
	public Guid Id => m_BackupRestore.Id;

	/// <summary>Gets the UNC path where the backup is stored. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the full directory where the output of the backup operation, or the source of the restore operation, is stored; for example, \\server_name\folder_name or C:\folder_name.</returns>
	public string Location
	{
		get
		{
			if (m_BackupRestore.BackupDevice != null)
			{
				return m_BackupRestore.BackupDevice.Location;
			}
			return string.Empty;
		}
	}

	/// <summary>When the operation is a backup, gets a value indicating whether the backup is full or incremental. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupMethodType" /> that specifies the method of the backup. </returns>
	public SPBackupMethodType BackupMethod => m_BackupRestore.BackupMethod;

	/// <summary>Gets a name for the backup method in the language of the current culture. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the translated name of <see cref="P:Microsoft.SharePoint.Administration.Backup.SPBackupRestoreConsoleObject.BackupMethod" />. </returns>
	public string LocalizedBackupMethod => m_BackupRestore.BackupMethod switch
	{
		SPBackupMethodType.Full => SPResource.GetString("SPBackupMethodTypeFull"), 
		SPBackupMethodType.Differential => SPResource.GetString("SPBackupMethodTypeDifferential"), 
		_ => SPResource.GetString("SPBackupMethodTypeNone"), 
	};

	/// <summary>When the operation is a restore, gets a value indicating whether the restoration creates a new tree of components or overwrites an existing one. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.Backup.SPRestoreMethodType" /> that specifies the restoration method.</returns>
	public SPRestoreMethodType RestoreMethod => m_BackupRestore.RestoreMethod;

	/// <summary>The user name of the person that requests the operation.</summary>
	/// <returns>A <see cref="T:System.String" /> representation of a user name. </returns>
	public string RequestedBy => m_BackupRestore.RequestedBy;

	/// <summary>Gets a value that indicates what phase of the backup or restore operation is underway. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupRestorePhaseType" /> that specifies the current phase of the backup or restore operation. </returns>
	public SPBackupRestorePhaseType CurrentPhase
	{
		get
		{
			UpdateTime();
			return m_BackupRestore.CurrentProcess;
		}
	}

	/// <summary>Gets the total number of components that the operation has backed up or restored so far.</summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the current total number of components that have been backed up or restored. </returns>
	public int NumberOfItemsCompleted
	{
		get
		{
			UpdateTime();
			return m_BackupRestore.NumberOfItemsCompleted;
		}
	}

	/// <summary>Gets the total number of components being backed up or restored by the operation. </summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the number of components that are processed by the operation. </returns>
	public int TotalItems
	{
		get
		{
			UpdateTime();
			return m_BackupRestore.TotalBackupRestoreItems;
		}
	}

	/// <summary>Gets the date and time at which the backup or restore operation started. </summary>
	/// <returns>A <see cref="T:System.DateTime" /> that represents the time that the backup or restore operation began. </returns>
	public DateTime StartTime
	{
		get
		{
			UpdateTime();
			return m_BackupRestore.StartTime;
		}
	}

	/// <summary>Gets the time and date that the operation finishes. </summary>
	/// <returns>A <see cref="T:System.DateTime" /> that represents the time that the backup or restore operation finishes. </returns>
	public DateTime FinishTime
	{
		get
		{
			UpdateTime();
			return m_BackupRestore.FinishTime;
		}
	}

	/// <summary>Gets the name of the backup or restore operation. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the operation.</returns>
	public string Name => m_BackupRestore.Name;

	/// <summary>Gets the name of the Windows SharePoint Services 3.0 component that is the top most component in the tree of components that the operation is backing up or restoring. </summary>
	/// <returns>A <see cref="T:System.String" /> that names the top component in the tree of components for the operation.</returns>
	public string TopComponent => m_BackupRestore.TopComponent;

	/// <summary>Gets the name of the Windows SharePoint Services 3.0 component that is the parent to the top most component in the tree of components that the operation is backing up or restoring. </summary>
	/// <returns>A <see cref="T:System.String" /> that names the parent of the top component in the tree of components for the operation.</returns>
	public string ParentTopComponent
	{
		get
		{
			UpdateTime();
			return m_BackupRestore.ParentTopComponent;
		}
	}

	/// <summary>Gets a value indicating whether the backup or restore operation has failed. </summary>
	/// <returns>true if the operation fails; otherwise, false.</returns>
	public bool IsFailure
	{
		get
		{
			UpdateTime();
			return m_BackupRestore.IsFailure;
		}
	}

	/// <summary>Gets a message explaining why the operation has failed. </summary>
	/// <returns>A <see cref="T:System.String" /> that reports a failure. </returns>
	public string FailureMessage
	{
		get
		{
			UpdateTime();
			return m_BackupRestore.FailureMessage;
		}
	}

	/// <summary>Gets a value that indicates whether the thread hosting the operation has an error. </summary>
	/// <returns>true if there is a thread error; otherwise, false. </returns>
	public bool HasThreadError => !string.IsNullOrEmpty(m_ThreadErrorMessage);

	/// <summary>Gets or sets a message explaining a thread error. </summary>
	/// <returns>A <see cref="T:System.String" /> that identifies what kind of thread error has occurred. </returns>
	public string ThreadErrorMessage
	{
		get
		{
			return m_ThreadErrorMessage;
		}
		internal set
		{
			m_ThreadErrorMessage = value;
		}
	}

	/// <summary>Gets an object that holds settings for the backup or restore operation. </summary>
	/// <returns>Either an <see cref="T:Microsoft.SharePoint.Administration.Backup.SPBackupSettings" /> or a <see cref="T:Microsoft.SharePoint.Administration.Backup.SPRestoreSettings" /> that holds settings for the operation such as the number of backup threads, if the operation is a backup, or the ID of the backup that is being restored, if the operation is a restore. </returns>
	public SPBackupRestoreSettings Settings
	{
		get
		{
			UpdateTime();
			return m_BackupRestore.Settings;
		}
	}

	internal SPBackupRestoreConsoleObject(SPBackupRestore backupRestore, SPBackupRestoreHistory history)
	{
		m_BackupRestore = backupRestore;
		m_History = history;
		m_LastAccessed = DateTime.UtcNow;
		m_ThreadErrorMessage = string.Empty;
	}

	private void UpdateTime()
	{
		m_LastAccessed = DateTime.UtcNow;
	}
}
