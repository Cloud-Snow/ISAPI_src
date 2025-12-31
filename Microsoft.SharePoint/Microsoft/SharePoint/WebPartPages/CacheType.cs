namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Defines the location of cache storage for caching Web Part values.</summary>
public enum CacheType
{
	/// <summary>No property values are cached.</summary>
	None,
	/// <summary>Store cached property values in the SharePoint database.</summary>
	Database,
	/// <summary>Store cached property values using the ASP.NET Cache object.</summary>
	CacheObject
}
