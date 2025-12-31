using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class FarmLevelStatistic : SPSimpleUsageEvent
{
	internal string AnalysisRun;

	internal string StatisticName;

	internal string SignalType;

	internal int Value;

	public FarmLevelStatistic(string pAnalysisRun, string pStatisticName, string pSignalType, int pValue)
	{
		AnalysisRun = pAnalysisRun;
		StatisticName = pStatisticName;
		SignalType = pSignalType;
		Value = pValue;
	}

	internal FarmLevelStatistic()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("AnalysisRun", AnalysisRun);
		dictionary.Add("StatisticName", StatisticName);
		dictionary.Add("SignalType", SignalType);
		dictionary.Add("Value", Value);
		SPSimpleUsageEventLog.WriteLog("FarmLevelStatistic", dictionary);
	}

	public static void WriteLog(string pAnalysisRun, string pStatisticName, string pSignalType, int pValue)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("AnalysisRun", pAnalysisRun);
		dictionary.Add("StatisticName", pStatisticName);
		dictionary.Add("SignalType", pSignalType);
		dictionary.Add("Value", pValue);
		SPSimpleUsageEventLog.WriteLog("FarmLevelStatistic", dictionary);
	}
}
