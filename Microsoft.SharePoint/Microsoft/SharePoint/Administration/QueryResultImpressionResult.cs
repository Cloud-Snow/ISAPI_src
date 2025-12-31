using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class QueryResultImpressionResult : SPSimpleUsageEvent
{
	internal int BlockType;

	internal int ResultPosition;

	internal string Url;

	internal string PageImpressionId;

	public QueryResultImpressionResult(int pBlockType, int pResultPosition, string pUrl, string pPageImpressionId)
	{
		BlockType = pBlockType;
		ResultPosition = pResultPosition;
		Url = pUrl;
		PageImpressionId = pPageImpressionId;
	}

	internal QueryResultImpressionResult()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("BlockType", BlockType);
		dictionary.Add("ResultPosition", ResultPosition);
		dictionary.Add("Url", Url);
		dictionary.Add("PageImpressionId", PageImpressionId);
		SPSimpleUsageEventLog.WriteLog("QueryResultImpressionResult", dictionary);
	}

	public static void WriteLog(int pBlockType, int pResultPosition, string pUrl, string pPageImpressionId)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("BlockType", pBlockType);
		dictionary.Add("ResultPosition", pResultPosition);
		dictionary.Add("Url", pUrl);
		dictionary.Add("PageImpressionId", pPageImpressionId);
		SPSimpleUsageEventLog.WriteLog("QueryResultImpressionResult", dictionary);
	}
}
