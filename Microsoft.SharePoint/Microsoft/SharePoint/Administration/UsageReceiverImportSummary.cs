using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class UsageReceiverImportSummary : SPSimpleUsageEvent
{
	internal string UsageReceiverName;

	internal string VmName;

	internal int NumberOfEntries;

	internal long TotalMilliseconds;

	internal int MaxEntryLatencySeconds;

	public UsageReceiverImportSummary(string pUsageReceiverName, string pVmName, int pNumberOfEntries, long pTotalMilliseconds, int pMaxEntryLatencySeconds)
	{
		UsageReceiverName = pUsageReceiverName;
		VmName = pVmName;
		NumberOfEntries = pNumberOfEntries;
		TotalMilliseconds = pTotalMilliseconds;
		MaxEntryLatencySeconds = pMaxEntryLatencySeconds;
	}

	internal UsageReceiverImportSummary()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("UsageReceiverName", UsageReceiverName);
		dictionary.Add("VmName", VmName);
		dictionary.Add("NumberOfEntries", NumberOfEntries);
		dictionary.Add("TotalMilliseconds", TotalMilliseconds);
		dictionary.Add("MaxEntryLatencySeconds", MaxEntryLatencySeconds);
		SPSimpleUsageEventLog.WriteLog("UsageReceiverImportSummary", dictionary);
	}

	public static void WriteLog(string pUsageReceiverName, string pVmName, int pNumberOfEntries, long pTotalMilliseconds, int pMaxEntryLatencySeconds)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("UsageReceiverName", pUsageReceiverName);
		dictionary.Add("VmName", pVmName);
		dictionary.Add("NumberOfEntries", pNumberOfEntries);
		dictionary.Add("TotalMilliseconds", pTotalMilliseconds);
		dictionary.Add("MaxEntryLatencySeconds", pMaxEntryLatencySeconds);
		SPSimpleUsageEventLog.WriteLog("UsageReceiverImportSummary", dictionary);
	}
}
