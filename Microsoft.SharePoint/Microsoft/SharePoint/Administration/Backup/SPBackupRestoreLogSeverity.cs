namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Specifies the severity of an issue that occurs during a backup or restore operation and is logged with a message.</summary>
public enum SPBackupRestoreLogSeverity
{
	Important = -1,
	None = 10,
	/// <summary>A fatal error that prevents the operation from completing.</summary>
	Error = 0,
	/// <summary>A problem requiring a warning, but not fatal.</summary>
	Warning = 3,
	/// <summary>An issue that is not a problem.</summary>
	Verbose = 7,
	WorkItem = 15
}
