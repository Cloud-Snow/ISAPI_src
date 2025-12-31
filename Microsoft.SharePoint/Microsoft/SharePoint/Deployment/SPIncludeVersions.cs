namespace Microsoft.SharePoint.Deployment;

/// <summary>Contains values that describe the versions to include in your export package. </summary>
public enum SPIncludeVersions
{
	/// <summary>(Default)  Include the last major version</summary>
	LastMajor = 1,
	/// <summary>Include the most recent version</summary>
	CurrentVersion,
	/// <summary>Include the last major and last minor versions </summary>
	LastMajorAndMinor,
	/// <summary>Include all versions</summary>
	All
}
