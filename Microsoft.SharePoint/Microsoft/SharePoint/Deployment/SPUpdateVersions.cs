namespace Microsoft.SharePoint.Deployment;

/// <summary>Specifies how the import operation handles existing files when importing an updated version.</summary>
public enum SPUpdateVersions
{
	/// <summary>Imports the updated version and appends versioning information, either minor or major version as specified in the import setting <see cref="P:Microsoft.SharePoint.Deployment.SPImportSettings.UpdateVersions" />.</summary>
	Append = 1,
	/// <summary>Deletes the existing version at the import destination and then imports the updated version of the file.</summary>
	Overwrite,
	/// <summary>Ignores versioning and imports the updated file.</summary>
	Ignore
}
