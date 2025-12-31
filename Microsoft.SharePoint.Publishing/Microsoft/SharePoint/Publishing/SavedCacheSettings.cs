namespace Microsoft.SharePoint.Publishing;

/// <summary>Structure used to save and restore the cache settings during a deployment import operation.</summary>
public struct SavedCacheSettings
{
	internal bool enableDebuggingOutput;

	internal int objectCacheSize;

	internal bool createCachePerRequest;

	internal int farmBlobCacheFlushCount;

	internal int farmCacheFlushCount;

	internal bool isImportInProgress;

	internal long lastImportStatusUpdateTicks;

	internal bool cbqFlushOnSiteChange;

	internal bool cbqFlushOnTimeChange;

	internal int cbqTimeToLive;

	internal int cbqMultiplier;
}
