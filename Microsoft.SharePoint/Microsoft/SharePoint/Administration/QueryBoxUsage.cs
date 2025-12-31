using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class QueryBoxUsage : SPSimpleUsageEvent
{
	internal string PageUrl;

	public QueryBoxUsage(string pPageUrl)
	{
		PageUrl = pPageUrl;
	}

	internal QueryBoxUsage()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PageUrl", PageUrl);
		SPSimpleUsageEventLog.WriteLog("QueryBoxUsage", dictionary);
	}

	public static void WriteLog(string pPageUrl)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PageUrl", pPageUrl);
		SPSimpleUsageEventLog.WriteLog("QueryBoxUsage", dictionary);
	}
}
