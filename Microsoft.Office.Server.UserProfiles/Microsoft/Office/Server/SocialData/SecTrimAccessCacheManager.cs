using System;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.SocialData;

internal static class SecTrimAccessCacheManager
{
	internal class Constants
	{
		internal const int MaxUrlLength = 2048;

		internal const int MaxKeyLength = 128;

		internal const string SecTrimAccessCachePrefix = "SecurityTrimSecTrimAccessCache";

		internal const int DataCacheLogDuration = 1000;

		internal const int DataCacheLockTimeout = 100;

		internal const int DataCacheCreationRetryTimeout = 30000;

		internal const int MaxCacheTTLMinutes = 1440;

		internal const int AuthoritativeAccessTTLMinutes = 1440;

		internal const int NonAuthoritativeAccessTTLMinutes = 15;

		internal const int ThrottledTTLMinutes = 5;

		internal const int MaxRetryCount = 5;

		internal const int MaxNumberOfCacheDataItem = 50;

		internal const bool CacheEnabled = true;

		internal const int NotThrottled = 0;

		internal const int Throttled = 1;
	}

	internal class Helpers
	{
		internal static bool ValidURI(Uri uri)
		{
			if (uri != null && !string.IsNullOrWhiteSpace(uri.ToString()) && (!(uri.Scheme != "http") || !(uri.Scheme != "https")))
			{
				return true;
			}
			return false;
		}

		internal static string ToDcsString(Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection secTrimAccessCacheDataCollection)
		{
			using (new SPMonitoredScope("SecTrimAccessCache.ToDcsString"))
			{
				return Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection>.ToDcsString(secTrimAccessCacheDataCollection);
			}
		}

		internal static Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection FromDcsString(string inputStr)
		{
			using (new SPMonitoredScope("SecTrimAccessCache.FromDcsString"))
			{
				return Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection>.FromDcsString(inputStr);
			}
		}
	}
}
