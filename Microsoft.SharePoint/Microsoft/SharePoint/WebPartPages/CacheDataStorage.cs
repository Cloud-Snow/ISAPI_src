namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Represents the type of caching to use when storing data for a data view.</summary>
public enum CacheDataStorage
{
	/// <summary>Do not cache.</summary>
	[Resources("", "", "DataViewWebPartCacheDataStorageOff")]
	eCDSOff,
	/// <summary>Store data in per user cache.</summary>
	[Resources("", "", "DataViewWebPartCacheDataStoragePerUser")]
	eCDSPerUser,
	/// <summary>Store data in a shared cache.</summary>
	[Resources("", "", "DataViewWebPartCacheDataStorageShared")]
	eCDSShared,
	/// <summary>Use default caching mode as specified for the view.</summary>
	[Resources("", "", "DataViewWebPartCacheDataStorageDefault")]
	eCDSDefault
}
