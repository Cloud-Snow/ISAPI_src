using System.Collections.Generic;
using System.Globalization;
using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint.DistributedCaching.Utilities;

internal sealed class SPDistributedItemsContainerInfoCollection
{
	internal static IList<SPDistributedItemsContainerInfo> SPDistributedItemsContainers
	{
		get
		{
			SPDistributedCacheClusterInfo sPDistributedCacheClusterInfo = SPDistributedCacheClusterInfoManager.Local.GetSPDistributedCacheClusterInfo(SPDistributedCacheClusterConfigHelper.SPDistributedCacheClusterName);
			string text = SPFarm.Local.Id.ToString();
			List<SPDistributedItemsContainerInfo> list = new List<SPDistributedItemsContainerInfo>();
			list.Add(new SPDistributedItemsContainerInfo(string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
			{
				SPDistributedCacheContainerType.DistributedDefaultCache.ToString(),
				text
			}), SPDistributedItemsContainerAttributes.Default, SPDistributedCacheContainerType.DistributedDefaultCache, sPDistributedCacheClusterInfo));
			list.Add(new SPDistributedItemsContainerInfo(string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
			{
				SPDistributedCacheContainerType.DistributedLogonTokenCache.ToString(),
				text
			}), SPDistributedItemsContainerAttributes.Default, SPDistributedCacheContainerType.DistributedLogonTokenCache, sPDistributedCacheClusterInfo));
			list.Add(new SPDistributedItemsContainerInfo(string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
			{
				SPDistributedCacheContainerType.DistributedActivityFeedCache.ToString(),
				text
			}), SPDistributedItemsContainerAttributes.Default, SPDistributedCacheContainerType.DistributedActivityFeedCache, sPDistributedCacheClusterInfo));
			list.Add(new SPDistributedItemsContainerInfo(string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
			{
				SPDistributedCacheContainerType.DistributedBouncerCache.ToString(),
				text
			}), SPDistributedItemsContainerAttributes.Default, SPDistributedCacheContainerType.DistributedBouncerCache, sPDistributedCacheClusterInfo));
			list.Add(new SPDistributedItemsContainerInfo(string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
			{
				SPDistributedCacheContainerType.DistributedServerToAppServerAccessTokenCache.ToString(),
				text
			}), SPDistributedItemsContainerAttributes.Default, SPDistributedCacheContainerType.DistributedServerToAppServerAccessTokenCache, sPDistributedCacheClusterInfo));
			list.Add(new SPDistributedItemsContainerInfo(string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
			{
				SPDistributedCacheContainerType.DistributedAccessCache.ToString(),
				text
			}), SPDistributedItemsContainerAttributes.HAEnabled, SPDistributedCacheContainerType.DistributedAccessCache, sPDistributedCacheClusterInfo));
			list.Add(new SPDistributedItemsContainerInfo(string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
			{
				SPDistributedCacheContainerType.DistributedFileLockThrottlerCache.ToString(),
				text
			}), SPDistributedItemsContainerAttributes.Default, SPDistributedCacheContainerType.DistributedFileLockThrottlerCache, sPDistributedCacheClusterInfo));
			list.Add(new SPDistributedItemsContainerInfo(string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
			{
				SPDistributedCacheContainerType.DistributedSearchCache.ToString(),
				text
			}), SPDistributedItemsContainerAttributes.Default, SPDistributedCacheContainerType.DistributedSearchCache, sPDistributedCacheClusterInfo));
			list.Add(new SPDistributedItemsContainerInfo(string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
			{
				SPDistributedCacheContainerType.DistributedSecurityTrimmingCache.ToString(),
				text
			}), SPDistributedItemsContainerAttributes.Default, SPDistributedCacheContainerType.DistributedSecurityTrimmingCache, sPDistributedCacheClusterInfo));
			list.Add(new SPDistributedItemsContainerInfo(string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
			{
				SPDistributedCacheContainerType.DistributedActivityFeedLMTCache.ToString(),
				text
			}), SPDistributedItemsContainerAttributes.NoEviction, SPDistributedCacheContainerType.DistributedActivityFeedLMTCache, sPDistributedCacheClusterInfo));
			list.Add(new SPDistributedItemsContainerInfo(string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
			{
				SPDistributedCacheContainerType.DistributedViewStateCache.ToString(),
				text
			}), SPDistributedItemsContainerAttributes.Default, SPDistributedCacheContainerType.DistributedViewStateCache, sPDistributedCacheClusterInfo));
			list.Add(new SPDistributedItemsContainerInfo(string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
			{
				SPDistributedCacheContainerType.DistributedSharedWithUserCache.ToString(),
				text
			}), SPDistributedItemsContainerAttributes.Default, SPDistributedCacheContainerType.DistributedSharedWithUserCache, sPDistributedCacheClusterInfo));
			list.Add(new SPDistributedItemsContainerInfo(string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
			{
				SPDistributedCacheContainerType.DistributedUnifiedGroupsCache.ToString(),
				text
			}), SPDistributedItemsContainerAttributes.Default, SPDistributedCacheContainerType.DistributedUnifiedGroupsCache, sPDistributedCacheClusterInfo));
			list.Add(new SPDistributedItemsContainerInfo(string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
			{
				SPDistributedCacheContainerType.DistributedResourceTallyCache.ToString(),
				text
			}), SPDistributedItemsContainerAttributes.Default, SPDistributedCacheContainerType.DistributedResourceTallyCache, sPDistributedCacheClusterInfo));
			list.Add(new SPDistributedItemsContainerInfo(string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
			{
				SPDistributedCacheContainerType.DistributedHealthScoreCache.ToString(),
				text
			}), SPDistributedItemsContainerAttributes.Default, SPDistributedCacheContainerType.DistributedHealthScoreCache, sPDistributedCacheClusterInfo));
			return list;
		}
	}
}
