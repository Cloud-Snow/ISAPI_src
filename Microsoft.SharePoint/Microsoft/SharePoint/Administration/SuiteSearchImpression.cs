using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class SuiteSearchImpression : SPSimpleUsageEvent
{
	internal string PageImpressionId;

	public SuiteSearchImpression(string pPageImpressionId)
	{
		PageImpressionId = pPageImpressionId;
	}

	internal SuiteSearchImpression()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PageImpressionId", PageImpressionId);
		SPSimpleUsageEventLog.WriteLog("SuiteSearchImpression", dictionary);
	}

	public static void WriteLog(string pPageImpressionId)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PageImpressionId", pPageImpressionId);
		SPSimpleUsageEventLog.WriteLog("SuiteSearchImpression", dictionary);
	}
}
