using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies whether the Recycle Bin is the end-user or site-collection Recycle Bin.</summary>
[SubsetCallableType]
public enum SPRecycleBinType
{
	NoRecycleBin,
	/// <summary>Specifies the end-user Recycle Bin. Value = 1.</summary>
	RecycleBin,
	/// <summary>Specifies the site-collection Recycle Bin. Value = 2.</summary>
	SiteRecycleBin
}
