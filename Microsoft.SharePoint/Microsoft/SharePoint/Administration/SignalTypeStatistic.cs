using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class SignalTypeStatistic : SPSimpleUsageEvent
{
	internal string Type;

	internal int NumberOfSignals;

	public SignalTypeStatistic(string pType, int pNumberOfSignals)
	{
		Type = pType;
		NumberOfSignals = pNumberOfSignals;
	}

	internal SignalTypeStatistic()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Type", Type);
		dictionary.Add("NumberOfSignals", NumberOfSignals);
		SPSimpleUsageEventLog.WriteLog("SignalTypeStatistic", dictionary);
	}

	public static void WriteLog(string pType, int pNumberOfSignals)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Type", pType);
		dictionary.Add("NumberOfSignals", pNumberOfSignals);
		SPSimpleUsageEventLog.WriteLog("SignalTypeStatistic", dictionary);
	}
}
