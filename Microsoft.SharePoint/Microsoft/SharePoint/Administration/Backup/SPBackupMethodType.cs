namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Specifies whether all content or only changed content is backed up.</summary>
public enum SPBackupMethodType
{
	/// <summary>Unspecified method. </summary>
	None,
	/// <summary>All content is backed up.</summary>
	Full,
	/// <summary>Only content that has changed since the last full back up is backed up.</summary>
	Differential
}
