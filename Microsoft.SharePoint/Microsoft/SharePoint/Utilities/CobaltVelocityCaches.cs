using System;
using System.Security.Permissions;
using Microsoft.SharePoint.DistributedCaching;
using Microsoft.SharePoint.DistributedCaching.Utilities;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

internal static class CobaltVelocityCaches
{
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	internal class SharedAccessCache : SPDistributedCache
	{
		private const int DefaultExpirationHours = 1;

		internal override Type ClassType => GetType();

		public SharedAccessCache()
			: base("SharedAccessCache", TimeSpan.FromHours(1.0), SPDistributedCacheContainerType.DistributedAccessCache, encryptData: false)
		{
		}
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	internal class SPBouncerStateCache : SPDistributedCache
	{
		private const int DefaultExpirationHours = 1;

		internal override Type ClassType => GetType();

		public SPBouncerStateCache()
			: base("Bouncer", TimeSpan.FromHours(1.0), SPDistributedCacheContainerType.DistributedBouncerCache, encryptData: false)
		{
		}
	}

	internal class FileLockThrottlerCache : SPDistributedCache
	{
		internal override Type ClassType => GetType();

		public FileLockThrottlerCache(double throttlingTimeoutInMinutes)
			: base("FileLockThrottler", TimeSpan.FromMinutes(throttlingTimeoutInMinutes), SPDistributedCacheContainerType.DistributedFileLockThrottlerCache, encryptData: false)
		{
		}
	}
}
