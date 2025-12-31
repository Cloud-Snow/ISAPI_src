namespace Microsoft.SharePoint.Publishing.Internal;

internal static class CachedListUtils
{
	internal const string MetadataNavigationSettingsPropName = "client_MOSS_MetadataNavigationSettings";

	public static string GetMetadataNavSettingsXmlNoCache(SPList sourceList)
	{
		if (CacheManagerFactory.ObjectCachePerRequestEnabled())
		{
			return CachedListByRequest.GetMetadataNavSettingsXmlNoCache(sourceList);
		}
		return CachedList.GetMetadataNavSettingsXmlNoCache(sourceList);
	}
}
