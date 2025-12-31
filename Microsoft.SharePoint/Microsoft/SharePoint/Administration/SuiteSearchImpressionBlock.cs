using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class SuiteSearchImpressionBlock : SPSimpleUsageEvent
{
	internal string PageImpressionId;

	internal string BlockIndex;

	internal string BlockType;

	internal string Latency;

	internal string SourcePageImpressionId;

	public SuiteSearchImpressionBlock(string pPageImpressionId, string pBlockIndex, string pBlockType, string pLatency, string pSourcePageImpressionId)
	{
		PageImpressionId = pPageImpressionId;
		BlockIndex = pBlockIndex;
		BlockType = pBlockType;
		Latency = pLatency;
		SourcePageImpressionId = pSourcePageImpressionId;
	}

	internal SuiteSearchImpressionBlock()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PageImpressionId", PageImpressionId);
		dictionary.Add("BlockIndex", BlockIndex);
		dictionary.Add("BlockType", BlockType);
		dictionary.Add("Latency", Latency);
		dictionary.Add("SourcePageImpressionId", SourcePageImpressionId);
		SPSimpleUsageEventLog.WriteLog("SuiteSearchImpressionBlock", dictionary);
	}

	public static void WriteLog(string pPageImpressionId, string pBlockIndex, string pBlockType, string pLatency, string pSourcePageImpressionId)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PageImpressionId", pPageImpressionId);
		dictionary.Add("BlockIndex", pBlockIndex);
		dictionary.Add("BlockType", pBlockType);
		dictionary.Add("Latency", pLatency);
		dictionary.Add("SourcePageImpressionId", pSourcePageImpressionId);
		SPSimpleUsageEventLog.WriteLog("SuiteSearchImpressionBlock", dictionary);
	}
}
