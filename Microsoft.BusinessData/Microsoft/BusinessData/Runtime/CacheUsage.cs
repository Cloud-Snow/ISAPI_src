namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents an enumeration that specifies the cache usage mode.</summary>
public enum CacheUsage
{
	/// <summary>Specifies the entity default cache usage. (=0)</summary>
	Default,
	/// <summary>Specifies no cache usage. All calls are made online. (=1)</summary>
	Online,
	/// <summary>Specifies cache to be the main source, online call may be made to get fresher data or if the data is not available in the cache. Modifying operations are queued. (=2)</summary>
	Cached,
	/// <summary>Specifies the cache as the only source. No calls are made online. (=3)</summary>
	Offline
}
