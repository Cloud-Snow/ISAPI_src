using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

public class PSCacheLog : SPSimpleUsageEvent
{
	internal string LoggingKey;

	internal string CacheContainer;

	internal bool IsCacheHit;

	internal int DurationMilliseconds;

	public PSCacheLog(string pLoggingKey, string pCacheContainer, bool pIsCacheHit, int pDurationMilliseconds)
	{
		LoggingKey = pLoggingKey;
		CacheContainer = pCacheContainer;
		IsCacheHit = pIsCacheHit;
		DurationMilliseconds = pDurationMilliseconds;
	}

	internal PSCacheLog()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("LoggingKey", LoggingKey);
		dictionary.Add("CacheContainer", CacheContainer);
		dictionary.Add("IsCacheHit", IsCacheHit);
		dictionary.Add("DurationMilliseconds", DurationMilliseconds);
		SPSimpleUsageEventLog.WriteLog("PSCacheLog", dictionary);
	}

	public static void WriteLog(string pLoggingKey, string pCacheContainer, bool pIsCacheHit, int pDurationMilliseconds)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("LoggingKey", pLoggingKey);
		dictionary.Add("CacheContainer", pCacheContainer);
		dictionary.Add("IsCacheHit", pIsCacheHit);
		dictionary.Add("DurationMilliseconds", pDurationMilliseconds);
		SPSimpleUsageEventLog.WriteLog("PSCacheLog", dictionary);
	}
}
