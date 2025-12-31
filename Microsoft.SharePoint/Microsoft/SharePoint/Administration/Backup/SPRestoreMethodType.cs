namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Specifies whether only content that does not already exist in the restore target is restored from the backup object or whether content with the same name as in the backup object is also overwritten. </summary>
public enum SPRestoreMethodType
{
	/// <summary>Undefined or unspecified method.</summary>
	None,
	/// <summary>Existing content is overwritten.</summary>
	Overwrite,
	/// <summary>Only new content is copied to the restore target.</summary>
	New
}
