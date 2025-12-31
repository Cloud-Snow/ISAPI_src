using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class AnalyticsUsageEntryUserIdMismatch : SPSimpleUsageEvent
{
	internal bool Anonymous;

	public AnalyticsUsageEntryUserIdMismatch(bool pAnonymous)
	{
		Anonymous = pAnonymous;
	}

	internal AnalyticsUsageEntryUserIdMismatch()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Anonymous", Anonymous);
		SPSimpleUsageEventLog.WriteLog("AnalyticsUsageEntryUserIdMismatch", dictionary);
	}

	public static void WriteLog(bool pAnonymous)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Anonymous", pAnonymous);
		SPSimpleUsageEventLog.WriteLog("AnalyticsUsageEntryUserIdMismatch", dictionary);
	}
}
