namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Specifies what stage in a backup or restore operation is currently underway.</summary>
public enum SPBackupRestorePhaseType
{
	/// <summary>The current object has not been selected for the backup or restore operation.</summary>
	NotSelected = -2,
	/// <summary>The operation has not started.</summary>
	NotStarted,
	/// <summary>The operation is starting.</summary>
	Starting,
	/// <summary>Preliminary steps for a backup are underway.</summary>
	OnPrepareBackup,
	/// <summary>The backup is underway.</summary>
	OnBackup,
	/// <summary>The backup stage is complete.</summary>
	OnBackupComplete,
	/// <summary>Preliminary steps for a restore operation are underway.</summary>
	OnPreRestore,
	/// <summary>The restore operation is underway.</summary>
	OnRestore,
	/// <summary>Post restore finalizing is underway.</summary>
	OnPostRestore,
	/// <summary>The operation is finished.</summary>
	Done,
	/// <summary>The operation is being aborted.</summary>
	Abort,
	Error
}
