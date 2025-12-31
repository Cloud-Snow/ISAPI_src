using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class OfflineOfficeGraphEdge : SPSimpleUsageEvent
{
	internal string QueryId;

	internal long FromNodeId;

	internal long ToNodeId;

	internal string FeatureName;

	internal string FeatureValue;

	internal DateTime FeatureComputationTime;

	public OfflineOfficeGraphEdge(string pQueryId, long pFromNodeId, long pToNodeId, string pFeatureName, string pFeatureValue, DateTime pFeatureComputationTime)
	{
		QueryId = pQueryId;
		FromNodeId = pFromNodeId;
		ToNodeId = pToNodeId;
		FeatureName = pFeatureName;
		FeatureValue = pFeatureValue;
		FeatureComputationTime = pFeatureComputationTime;
	}

	internal OfflineOfficeGraphEdge()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("QueryId", QueryId);
		dictionary.Add("FromNodeId", FromNodeId);
		dictionary.Add("ToNodeId", ToNodeId);
		dictionary.Add("FeatureName", FeatureName);
		dictionary.Add("FeatureValue", FeatureValue);
		dictionary.Add("FeatureComputationTime", FeatureComputationTime);
		SPSimpleUsageEventLog.WriteLog("OfflineOfficeGraphEdge", dictionary);
	}

	public static void WriteLog(string pQueryId, long pFromNodeId, long pToNodeId, string pFeatureName, string pFeatureValue, DateTime pFeatureComputationTime)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("QueryId", pQueryId);
		dictionary.Add("FromNodeId", pFromNodeId);
		dictionary.Add("ToNodeId", pToNodeId);
		dictionary.Add("FeatureName", pFeatureName);
		dictionary.Add("FeatureValue", pFeatureValue);
		dictionary.Add("FeatureComputationTime", pFeatureComputationTime);
		SPSimpleUsageEventLog.WriteLog("OfflineOfficeGraphEdge", dictionary);
	}
}
