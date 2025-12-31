using System;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Specifies the parameters for an operation.</summary>
public sealed class OperationMode : MarshalByRefObject
{
	private static OperationMode online = new OperationMode(CacheUsage.Online);

	private static OperationMode offline = new OperationMode(CacheUsage.Offline);

	private static OperationMode cachedWithImmediateRefresh = new OperationMode(CacheUsage.Cached, new TimeSpan(0L));

	private static OperationMode cachedWithoutRefresh = new OperationMode(CacheUsage.Cached);

	private CacheUsage cacheUsage;

	private TimeSpan freshness;

	private bool allowPartialData;

	private bool doNotDetectConflicts;

	/// <summary>Indicates that the item should be read from the back-end. </summary>
	/// <returns>The operation mode of the item.</returns>
	public static OperationMode Online => online;

	/// <summary>Indicates that the item should be read from the cache. </summary>
	/// <returns>The operation mode of the item.</returns>
	public static OperationMode Offline => offline;

	/// <summary>Indicates that the item should be read from the back-end if available, and the cache should be refreshed.</summary>
	/// <returns>The operation mode of the item.</returns>
	public static OperationMode CachedWithImmediateRefresh => cachedWithImmediateRefresh;

	/// <summary>Indicates that the item should be read from the cache if it is available.</summary>
	/// <returns>The operation mode of the item.</returns>
	public static OperationMode CachedWithoutRefresh => cachedWithoutRefresh;

	/// <summary>Checks to see if the operation should return partial data.</summary>
	/// <returns>true if it should return partial data; otherwise, false.</returns>
	public bool AllowPartialData => allowPartialData;

	/// <summary>Determines how fresh the data is requested.</summary>
	/// <returns>Type: <see cref="T:System.TimeSpan" />.The time span of the data.</returns>
	public TimeSpan Freshness => freshness;

	/// <summary>Determines how the cache should be used.</summary>
	/// <returns>Type: <see cref="T:Microsoft.BusinessData.Runtime.CacheUsage" />.The cache usage.</returns>
	public CacheUsage CacheUsage => cacheUsage;

	/// <summary>Checks to see whether the conflicts should be ignored.</summary>
	/// <returns>Type: <see cref="T:System.Boolean" />.true if it should be ignored; otherwise, false.</returns>
	public bool DoNotDetectConflicts
	{
		get
		{
			return doNotDetectConflicts;
		}
		set
		{
			doNotDetectConflicts = value;
		}
	}

	/// <summary>Constructs a new instance of the class.</summary>
	public OperationMode()
	{
		cacheUsage = CacheUsage.Default;
		freshness = TimeSpan.MaxValue;
	}

	/// <summary>Creates a new operation mode with a specified cache mode.</summary>
	/// <param name="cacheUsage">The specified cache mode.</param>
	public OperationMode(CacheUsage cacheUsage)
		: this()
	{
		this.cacheUsage = cacheUsage;
	}

	/// <summary>Creates a new operation mode with specified cache mode, and optionally allowing partial data.</summary>
	/// <param name="cacheUsage">The cache mode to use.</param>
	/// <param name="allowPartialData">Whether to allow partial data or not.</param>
	public OperationMode(CacheUsage cacheUsage, bool allowPartialData)
		: this()
	{
		this.cacheUsage = cacheUsage;
		this.allowPartialData = allowPartialData;
	}

	/// <summary>Creates a new operation mode with specified cache usage and freshness criterion.</summary>
	/// <param name="cacheUsage">The cache mode to use.</param>
	/// <param name="freshness">The attempted freshness.</param>
	public OperationMode(CacheUsage cacheUsage, TimeSpan freshness)
		: this()
	{
		if (freshness.Ticks < 0)
		{
			throw new ArgumentOutOfRangeException("freshness");
		}
		this.cacheUsage = cacheUsage;
		this.freshness = freshness;
	}

	/// <summary>Creates a new operation mode with specified cache usage, freshness criterion, and optionally accepting partial data.</summary>
	/// <param name="cacheUsage">The cache mode to use.</param>
	/// <param name="freshness">The attempted freshness.</param>
	/// <param name="allowPartialData">Whether to allow partial data or not.</param>
	public OperationMode(CacheUsage cacheUsage, TimeSpan freshness, bool allowPartialData)
		: this()
	{
		if (freshness.Ticks < 0)
		{
			throw new ArgumentOutOfRangeException("freshness");
		}
		this.cacheUsage = cacheUsage;
		this.freshness = freshness;
		this.allowPartialData = allowPartialData;
	}

	/// <summary>Creates a new operation mode with specified cache usage, freshness criterion, and optionally accepting partial data and ignoring conflicts.</summary>
	/// <param name="cacheUsage">The cache mode to use.</param>
	/// <param name="freshness">The attempted freshness.</param>
	/// <param name="allowPartialData">Whether to allow partial data or not.</param>
	/// <param name="doNotDetectConflicts">Whether to ignore conflicts or not.</param>
	public OperationMode(CacheUsage cacheUsage, TimeSpan freshness, bool allowPartialData, bool doNotDetectConflicts)
		: this()
	{
		if (freshness.Ticks < 0)
		{
			throw new ArgumentOutOfRangeException("freshness");
		}
		this.cacheUsage = cacheUsage;
		this.freshness = freshness;
		this.allowPartialData = allowPartialData;
		this.doNotDetectConflicts = doNotDetectConflicts;
	}

	/// <summary>Creates a new operation mode optionally allowing partial data.</summary>
	/// <param name="allowPartialData">Whether to allow partial data or not.</param>
	public OperationMode(bool allowPartialData)
		: this()
	{
		this.allowPartialData = allowPartialData;
	}

	/// <summary>Creates a new operation mode optionally allowing partial data and/or ignoring conflicts.</summary>
	/// <param name="allowPartialData">Whether to allow partial data or not.</param>
	/// <param name="doNotDetectConflicts">Whether to ignore conflicts or not.</param>
	public OperationMode(bool allowPartialData, bool doNotDetectConflicts)
		: this()
	{
		this.allowPartialData = allowPartialData;
		this.doNotDetectConflicts = doNotDetectConflicts;
	}
}
