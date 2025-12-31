namespace Microsoft.SharePoint.Deployment;

/// <summary>Provides the level of access that is allowed to the metadictionary that stores metainfo for specified files and folders.</summary>
public enum MetaInfoAccess
{
	/// <summary>The file or folder is accessible as a read-only object.</summary>
	ReadOnly,
	/// <summary>The file or folder is accessible as an object that can be edited.</summary>
	ReadWrite,
	/// <summary>The file or folder is not an accessible object.</summary>
	NoAccess
}
