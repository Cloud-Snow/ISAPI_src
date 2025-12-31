using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class QueryBoxDisplay : SPSimpleUsageEvent
{
	internal string WebTemplate;

	internal string PageTemplate;

	public QueryBoxDisplay(string pWebTemplate, string pPageTemplate)
	{
		WebTemplate = pWebTemplate;
		PageTemplate = pPageTemplate;
	}

	internal QueryBoxDisplay()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("WebTemplate", WebTemplate);
		dictionary.Add("PageTemplate", PageTemplate);
		SPSimpleUsageEventLog.WriteLog("QueryBoxDisplay", dictionary);
	}

	public static void WriteLog(string pWebTemplate, string pPageTemplate)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("WebTemplate", pWebTemplate);
		dictionary.Add("PageTemplate", pPageTemplate);
		SPSimpleUsageEventLog.WriteLog("QueryBoxDisplay", dictionary);
	}
}
